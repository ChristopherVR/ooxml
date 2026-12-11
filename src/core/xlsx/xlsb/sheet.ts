// A worksheet part (`xl/worksheets/sheetN.bin`, [MS-XLSB] 2.1.7.62) on the workbook model: every
// cell record with its cached value, formula text where the tokens decode, rich text and style,
// shared and array formulas, row and column formats, the view, merges, hyperlinks, protection and
// page setup. Features this reader does not load are counted for the workbook's warnings.
import { BIFF_ERRORS } from '@christophervr/ole2/legacy-excel-workbook-ptg-text';
import {
	cellError,
	isErrorCode,
	type Cell,
	type CellValue,
	type Font,
	type PageSetup,
	type RowInfo,
	type Worksheet,
} from '../model';
import { stripFuturePrefixes } from '../read/formula-text';
import { createWorksheet } from '../workbook';
import { SheetValidations } from './data-validation';
import { decodeFormula, expReference, type FormulaContext } from './formula';
import { RT } from './ids';
import { readSheetProtection, readSheetProtectionIso } from './protection';
import { Cursor, MAX_COL, MAX_ROW, onGrid, readRecords, type XlsbRecord } from './records';
import {
	readColumn,
	readFormatInfo,
	readHeaderFooter,
	readHyperlink,
	readMargins,
	readPageSetup,
	readPane,
	readSelection,
	readView,
	readWsProp,
	toRange,
} from './sheet-props';
import { readRichStr, type XlsbString } from './strings';

export interface SheetReadContext {
	part: string;
	maxRecords: number;
	strings: readonly XlsbString[];
	fonts: readonly Font[];
	styleOf: (xf: number) => number;
	formulas: FormulaContext;
	/** The target of one of the part's relationships (hyperlink URLs). */
	relTarget: (relId: string) => string | undefined;
}

/** What the sheet held that the model does not get. */
export interface SheetReport {
	undecodedFormulas: number;
	missingStrings: number;
	phonetic: boolean;
	unsupported: Set<string>;
}

const error = (code: number): CellValue => {
	const text = BIFF_ERRORS[code];
	return cellError(text && isErrorCode(text) ? text : '#N/A');
};

/** `RkNumber`: a 30-bit integer or the high bits of a double, optionally divided by 100. */
export function rkNumber(raw: number): number {
	let value: number;
	if (raw & 0x02) value = (raw | 0) >> 2;
	else {
		const view = new DataView(new ArrayBuffer(8));
		view.setUint32(4, raw & 0xfffffffc, true);
		value = view.getFloat64(0, true);
	}
	return raw & 0x01 ? value / 100 : value;
}

interface Pending {
	row: number;
	col: number;
	cell: Cell;
	rgce: Uint8Array;
	extra: Uint8Array;
}

/** A shared or array formula: its range and tokens (`BrtShrFmla`, `BrtArrFmla`). */
interface Group {
	range: { r1: number; r2: number; c1: number; c2: number };
	rgce: Uint8Array;
	extra: Uint8Array;
	array: boolean;
}

const UNSUPPORTED: Readonly<Partial<Record<number, string>>> = {
	[RT.beginCondFormatting]: 'conditional formatting',
};

export function readSheet(
	bytes: Uint8Array,
	name: string,
	sheetId: number,
	ctx: SheetReadContext,
): { sheet: Worksheet; report: SheetReport } {
	const sheet = createWorksheet(name, sheetId);
	const report: SheetReport = {
		undecodedFormulas: 0,
		missingStrings: 0,
		phonetic: false,
		unsupported: new Set(),
	};
	const pending: Pending[] = [];
	const groups = new Map<string, Group>();
	const page: PageSetup = {};
	let row = -1;
	let activePane = 3;
	let selection: ReturnType<typeof readSelection> | undefined;
	let inFilter = false;
	const validations = new SheetValidations(sheet.dataValidations);

	const put = (col: number, cell: Cell) => {
		if (row < 0 || row > MAX_ROW || col > MAX_COL) return;
		let cells = sheet.rows.get(row);
		if (!cells) sheet.rows.set(row, (cells = new Map()));
		cells.set(col, cell);
	};
	const cellHead = (cursor: Cursor) => {
		const col = cursor.u32();
		const style = cursor.u32() & 0xffffff;
		const cell: Cell = { value: null };
		const styleId = ctx.styleOf(style);
		if (styleId) cell.styleId = styleId;
		return { col, cell };
	};
	const formula = (cursor: Cursor, col: number, cell: Cell) => {
		cursor.skip(2);
		const rgce = cursor.bytes(cursor.u32());
		const extra = cursor.bytes(cursor.u32());
		pending.push({ row, col, cell, rgce, extra });
		put(col, cell);
	};
	const text = (value: XlsbString, cell: Cell) => {
		cell.value = value.text;
		if (value.runs) cell.richText = value.runs;
		if (value.phonetic) report.phonetic = true;
	};

	for (const record of readRecords(bytes, ctx.part, ctx.maxRecords) as XlsbRecord[]) {
		const cursor = new Cursor(record.data, ctx.part);
		validations.read(record.type, cursor);
		if (inFilter && record.type !== 162) {
			report.unsupported.add('filter criteria');
			continue;
		}
		switch (record.type) {
			case RT.rowHdr: {
				row = cursor.u32();
				readRow(cursor, row, sheet, ctx);
				break;
			}
			case RT.cellBlank: {
				const { col, cell } = cellHead(cursor);
				if (cell.styleId) put(col, cell);
				break;
			}
			case RT.cellRk:
			case RT.cellReal:
			case RT.cellBool:
			case RT.cellError:
			case RT.cellSt:
			case RT.cellIsst:
			case RT.cellRString: {
				const { col, cell } = cellHead(cursor);
				if (record.type === RT.cellRk) cell.value = rkNumber(cursor.u32());
				else if (record.type === RT.cellReal) cell.value = cursor.f64();
				else if (record.type === RT.cellBool) cell.value = cursor.u8() !== 0;
				else if (record.type === RT.cellError) cell.value = error(cursor.u8());
				else if (record.type === RT.cellSt) cell.value = cursor.wide();
				else if (record.type === RT.cellRString) text(readRichStr(cursor, ctx.fonts), cell);
				else {
					const shared = ctx.strings[cursor.u32()];
					if (shared) text(shared, cell);
					else report.missingStrings++;
				}
				if (cell.value !== null || cell.styleId) put(col, cell);
				break;
			}
			case RT.fmlaString:
			case RT.fmlaNum:
			case RT.fmlaBool:
			case RT.fmlaError: {
				const { col, cell } = cellHead(cursor);
				if (record.type === RT.fmlaString) cell.value = cursor.wide();
				else if (record.type === RT.fmlaNum) cell.value = cursor.f64();
				else if (record.type === RT.fmlaBool) cell.value = cursor.u8() !== 0;
				else cell.value = error(cursor.u8());
				formula(cursor, col, cell);
				break;
			}
			case RT.shrFmla:
			case RT.arrFmla: {
				const range = cursor.rfx();
				if (record.type === RT.arrFmla) cursor.skip(1);
				const rgce = cursor.bytes(cursor.u32());
				const extra = cursor.bytes(cursor.u32());
				if (onGrid(range))
					groups.set(`${range.r1},${range.c1}`, {
						range,
						rgce,
						extra,
						array: record.type === RT.arrFmla,
					});
				break;
			}
			case RT.wsProp:
				readWsProp(cursor, sheet);
				break;
			case RT.wsFmtInfo:
				readFormatInfo(cursor, sheet);
				break;
			case RT.colInfo: {
				const column = readColumn(cursor, ctx.styleOf);
				if (column) sheet.columns.push(column);
				break;
			}
			case RT.wsView:
				readView(cursor, sheet);
				break;
			case RT.pane: {
				const pane = readPane(cursor, sheet);
				activePane = pane.active;
				if (pane.split) report.unsupported.add('split panes');
				break;
			}
			case RT.sel: {
				const read = readSelection(cursor);
				if (!selection || read.pane === activePane) selection = read;
				break;
			}
			case RT.mergeCell: {
				const range = cursor.rfx();
				if (onGrid(range)) sheet.merges.push(toRange(range));
				break;
			}
			case RT.hLink: {
				const link = readHyperlink(cursor, ctx.relTarget);
				if (link) sheet.hyperlinks.push(link);
				break;
			}
			case RT.sheetProtection: {
				const protection = readSheetProtection(cursor);
				if (protection) sheet.protection = { ...sheet.protection, ...protection };
				break;
			}
			case RT.sheetProtectionIso: {
				const protection = readSheetProtectionIso(cursor);
				if (protection) sheet.protection = { ...sheet.protection, ...protection };
				break;
			}
			case RT.beginAFilter: {
				const range = cursor.rfx();
				if (onGrid(range)) sheet.autoFilter = { range: toRange(range) };
				inFilter = true;
				break;
			}
			case 162:
				inFilter = false;
				break;
			case 476:
				page.margins = readMargins(cursor);
				break;
			case 478:
				readPageSetup(cursor, page);
				break;
			case RT.beginHeaderFooter:
				readHeaderFooter(cursor, page);
				break;
			default: {
				const what = UNSUPPORTED[record.type];
				if (what) report.unsupported.add(what);
			}
		}
	}
	if (validations.incomplete) report.unsupported.add('data validation');
	if (Object.keys(page).length) sheet.pageSetup = page;
	if (selection && !isDefaultSelection(selection, sheet))
		sheet.view.selection = { active: selection.active, ranges: selection.ranges };
	report.undecodedFormulas = resolveFormulas(pending, groups, ctx.formulas);
	return { sheet, report };
}

/** Only A1 selected on an unfrozen sheet: what a sheet view without a selection means. */
function isDefaultSelection(
	selection: ReturnType<typeof readSelection>,
	sheet: Worksheet,
): boolean {
	const [range, ...rest] = selection.ranges;
	const a1 = (at: { row: number; col: number }) => at.row === 0 && at.col === 0;
	return (
		!sheet.view.freeze &&
		a1(selection.active) &&
		!rest.length &&
		(!range || (a1(range.start) && a1(range.end)))
	);
}

/** `BrtRowHdr`: the row's height (twips), style and flags. */
function readRow(cursor: Cursor, row: number, sheet: Worksheet, ctx: SheetReadContext): void {
	const xf = cursor.u32();
	const height = cursor.u16() / 20;
	const flags = cursor.u16();
	if (row > MAX_ROW) return;
	const info: RowInfo = {};
	const custom = (flags & 0x2000) !== 0;
	if (custom || height !== sheet.defaultRowHeight) info.height = height;
	if (custom) info.customHeight = true;
	if (flags & 0x1000) info.hidden = true;
	const level = (flags >> 8) & 0x07;
	if (level) info.outlineLevel = level;
	if (flags & 0x0800) info.collapsed = true;
	if (flags & 0x01) info.thickTop = true;
	if (flags & 0x02) info.thickBot = true;
	if (flags & 0x4000) {
		const styleId = ctx.styleOf(xf);
		if (styleId) info.styleId = styleId;
	}
	if (Object.keys(info).length) sheet.rowInfo.set(row, info);
}

/**
 * Turns the formula tokens into text: a plain formula on its cell, an array formula on its first
 * cell with the array range, a shared formula on every cell relative to that cell. Returns how many
 * formula cells kept only their value.
 */
function resolveFormulas(
	pending: readonly Pending[],
	groups: ReadonlyMap<string, Group>,
	context: FormulaContext,
): number {
	let undecoded = 0;
	for (const item of pending) {
		const exp = expReference(item.rgce, item.extra);
		let text: string | undefined;
		if (exp) {
			const group = groups.get(`${exp.row},${exp.col}`);
			if (group?.array) {
				if (item.row !== exp.row || item.col !== exp.col) continue;
				text = decodeFormula(group.rgce, group.extra, context);
				if (text !== undefined) item.cell.arrayRange = toRange(group.range);
			} else if (group) {
				text = decodeFormula(group.rgce, group.extra, context, item);
				if (text !== undefined) item.cell.legacyFormula = true;
			}
		} else {
			text = decodeFormula(item.rgce, item.extra, context);
			if (text !== undefined) item.cell.legacyFormula = true;
		}
		if (text === undefined) {
			undecoded++;
			continue;
		}
		item.cell.formula = stripFuturePrefixes(text);
	}
	return undecoded;
}
