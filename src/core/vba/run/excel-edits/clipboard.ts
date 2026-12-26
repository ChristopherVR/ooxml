// Copy, Cut, Paste and PasteSpecial between ranges of the workbook. What a macro copied is only
// remembered as a place, for this run: the system clipboard is neither read nor written.
import {
	MAX_COL,
	MAX_ROW,
	rangesIntersect,
	rangeSize,
	type CellRange,
} from '../../../xlsx/address';
import type { ClipboardPayload, PasteOptions } from '../../../xlsx/edit/types';
import type { ExcelSheetEdit } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostMember } from '../protocol';
import type { VbaWireValue } from '../wire';
import { choose, code, flag, given, TRUE, unsupported } from './arguments';
import { columnStyle, exactly } from './dress';
import {
	attempt,
	bounded,
	colsIn,
	fail,
	MAX_CELLS,
	MAX_ROWS,
	open,
	permit,
	permitCells,
	permitMerges,
	rowsIn,
	together,
	TOO_LARGE,
	visited,
	wholeColumns,
	wholeRows,
} from './edit';
import { method, type Members } from './members';
import { release, type Copied, type RunState } from './run-state';

export const pasteConstants = {
	xlCopy: 1,
	xlCut: 2,
	xlPasteAll: -4104,
	xlPasteFormulas: -4123,
	xlPasteValues: -4163,
	xlPasteFormats: -4122,
	xlPasteComments: -4144,
	xlPasteValidation: 6,
	xlPasteAllExceptBorders: 7,
	xlPasteColumnWidths: 8,
	xlPasteFormulasAndNumberFormats: 11,
	xlPasteValuesAndNumberFormats: 12,
	xlPasteAllUsingSourceTheme: 13,
	xlPasteAllMergingConditionalFormats: 14,
	xlPasteSpecialOperationNone: -4142,
	xlPasteSpecialOperationAdd: 2,
	xlPasteSpecialOperationSubtract: 3,
	xlPasteSpecialOperationMultiply: 4,
	xlPasteSpecialOperationDivide: 5,
};

export const clipboardMembers: VbaHostMember[] = [
	method('Copy', 'Destination'),
	method('Cut', 'Destination'),
	method('PasteSpecial', 'Paste Operation SkipBlanks Transpose'),
];

type Mode = NonNullable<PasteOptions['mode']>;
/** The paste mode of each XlPasteType, and whether the number formats come with it. */
const modes = new Map<number, [Mode, boolean?]>([
	[-4104, ['all']],
	[13, ['all']],
	[14, ['mergeFormats']],
	[7, ['noBorders']],
	[-4163, ['values']],
	[12, ['values', true]],
	[-4123, ['formulas']],
	[11, ['formulas', true]],
	[-4122, ['formats']],
	[8, ['widths']],
	[-4144, ['comments']],
	[6, ['validation']],
]);
const operations = new Map<number, NonNullable<PasteOptions['operation']>>([
	[-4142, 'none'],
	[2, 'add'],
	[3, 'subtract'],
	[4, 'multiply'],
	[5, 'divide'],
]);

/** What a paste asks for besides the core's own options. */
export interface Paste extends PasteOptions {
	readonly numbers?: boolean;
}
export interface Place {
	readonly sheet: VbaWorksheetPort;
	readonly areas: readonly CellRange[];
}
export interface ClipboardHost {
	place(range: VbaWireValue): Place;
	/** `moved` cells raise Change before what depends on them is computed. */
	changed(sheet: VbaWorksheetPort, areas: readonly CellRange[], moved?: boolean): void;
	/** Selects what was pasted, when its sheet is the one on screen. */
	follow(sheet: VbaWorksheetPort, area: CellRange): void;
}

const AT_EDGE = 'Whole rows and columns are pasted at the edge of the sheet.';
export const bandOf = (from: number, count: number, columns: boolean): CellRange =>
	columns
		? { start: { row: 0, col: from }, end: { row: MAX_ROW, col: from + count - 1 } }
		: { start: { row: from, col: 0 }, end: { row: from + count - 1, col: MAX_COL } };

/** What a copy or cut of these cells holds now. */
export function take({ cut, sheet, areas }: Pick<Copied, 'cut' | 'sheet' | 'areas'>) {
	const edit = open(sheet);
	bounded(edit, areas);
	const [area] = areas;
	if (!area || (cut && areas.length > 1)) throw new VbaHostError(1004);
	if (cut) {
		permitCells(edit, areas);
		permitMerges(edit, areas);
	}
	const payload = attempt(() =>
		cut
			? edit.session.cut(edit.index, area)
			: areas.length > 1
				? edit.session.copyAreas(edit.index, [...areas])
				: edit.session.copy(edit.index, area),
	);
	return { edit, payload, area };
}

/** Whole columns or rows take the place of what was there, with their formats and sizes. */
function pasteBand(
	edit: ExcelSheetEdit,
	from: { edit: ExcelSheetEdit; area: CellRange; payload: ClipboardPayload },
	at: number,
	columns: boolean,
	request: Paste,
): CellRange {
	const { session, index } = edit;
	const count = columns ? colsIn(from.area) : rowsIn(from.area);
	if (at + count - 1 > (columns ? MAX_COL : MAX_ROW))
		throw fail('The paste area extends beyond the sheet.');
	if (!columns && count > MAX_ROWS) throw fail(TOO_LARGE);
	const band = bandOf(at, count, columns);
	permit(edit);
	permitMerges(edit, [band]);
	const { mode = 'all', skipBlanks, operation = 'none' } = request;
	const looks = mode === 'all' || mode === 'mergeFormats' || mode === 'noBorders';
	// The source is read before the cells of an overlapping target go.
	const lines = Array.from({ length: count }, (_, i) => {
		const line = (columns ? from.area.start.col : from.area.start.row) + i;
		const info = from.edit.sheet.rowInfo.get(line);
		return {
			style: columns ? columnStyle(from.edit, line) : (info?.styleId ?? 0),
			height: columns || !info?.customHeight ? undefined : info.height,
		};
	});
	const { styles } = from.edit.book;
	const start = columns ? { row: 0, col: at } : { row: at, col: 0 };
	if (!skipBlanks && operation === 'none' && mode !== 'widths') {
		if (looks) session.clearRange(index, band, 'all');
		else if (mode === 'values' || mode === 'formulas') session.clearRange(index, band, 'contents');
		else if (mode === 'formats') session.clearRange(index, band, 'formats');
	}
	if (looks || mode === 'formats')
		lines.forEach(({ style }, i) => {
			const own = columns ? columnStyle(edit, at + i) : edit.sheet.rowInfo.get(at + i)?.styleId;
			if (style || own)
				session.applyStyle(
					index,
					[bandOf(at + i, 1, columns)],
					exactly(styles[style] ?? styles[0]!),
				);
		});
	session.paste(index, start, from.payload, request);
	if (looks && columns) session.paste(index, start, from.payload, 'widths');
	if (looks)
		lines.forEach(({ height }, i) => {
			if (height !== undefined) session.setRowHeight(index, [at + i], height);
		});
	return band;
}

/** Pastes with the checks of the editor's own command and returns the cells it filled. */
export function paste(
	host: ClipboardHost,
	from: Pick<Copied, 'cut' | 'sheet' | 'areas'>,
	to: Place,
	request: Paste = {},
): CellRange {
	const [target] = to.areas;
	if (!target || to.areas.length > 1) throw new VbaHostError(1004);
	const source = take(from);
	const { payload, area } = source;
	const edit = open(to.sheet);
	if (edit.session !== source.edit.session) throw unsupported('Copying between two workbooks');
	const { numbers, ...options } = request;
	const single = from.areas.length === 1;
	const columns = single && wholeColumns(area);
	const banded = columns || (single && wholeRows(area));
	let filled: CellRange;
	if (banded && !from.cut) {
		const start = columns ? target.start.col : target.start.row;
		if (request.transpose) throw unsupported('Transposing whole rows or columns');
		if ((columns ? target.start.row : target.start.col) !== 0) throw fail(AT_EDGE);
		const size = columns ? colsIn(area) : rowsIn(area);
		const asked = columns
			? wholeColumns(target)
				? colsIn(target)
				: 1
			: wholeRows(target)
				? rowsIn(target)
				: 1;
		const times = asked % size ? 1 : asked / size;
		const extent = visited(source.edit, area);
		if (extent && rangeSize(extent) * times > MAX_CELLS) throw fail(TOO_LARGE);
		filled = bandOf(start, size * times, columns);
		together(edit, () => {
			for (let i = 0; i < times; i++) pasteBand(edit, source, start + i * size, columns, options);
			if (numbers) numberFormats(edit, filled, payload);
		});
	} else {
		if (!banded && (wholeColumns(target) || wholeRows(target)))
			throw fail('Select one cell or an area of the size of the copied cells to paste.');
		const { rows, cols } = payload.cells;
		const [height, width] = request.transpose ? [cols, rows] : [rows, cols];
		const one = from.cut || rangeSize(target) === 1;
		if (banded && (columns ? target.start.row : target.start.col) !== 0) throw fail(AT_EDGE);
		filled = one
			? banded
				? bandOf(
						columns ? target.start.col : target.start.row,
						columns ? colsIn(area) : rowsIn(area),
						columns,
					)
				: {
						start: target.start,
						end: { row: target.start.row + height - 1, col: target.start.col + width - 1 },
					}
			: target;
		if (filled.end.row > MAX_ROW || filled.end.col > MAX_COL)
			throw fail('The paste area extends beyond the sheet.');
		if (from.cut && rangeSize(target) > 1 && rangeSize(target) !== rangeSize(filled))
			throw fail('The cut and paste areas are not the same size.');
		bounded(edit, [filled]);
		if (request.mode === 'widths') permit(edit, 'formatColumns');
		else if (banded) permit(edit);
		else permitCells(edit, [filled]);
		if (request.mode !== 'widths') permitMerges(edit, [filled]);
		together(edit, () => {
			edit.session.paste(edit.index, one ? target.start : target, payload, options);
			if (numbers) numberFormats(edit, filled, payload, request.transpose);
		});
	}
	if (request.mode !== 'widths') host.changed(to.sheet, [filled], true);
	if (from.cut && !(edit.index === source.edit.index && rangesIntersect(area, filled)))
		host.changed(from.sheet, [area], true);
	return filled;
}

/** Gives pasted values or formulas the number formats of the cells they came from. */
function numberFormats(
	edit: ExcelSheetEdit,
	filled: CellRange,
	{ cells }: ClipboardPayload,
	transpose = false,
): void {
	const byFormat = new Map<string, CellRange[]>();
	const height = transpose ? cells.cols : cells.rows;
	const width = transpose ? cells.rows : cells.cols;
	const part = visited(edit, filled);
	if (!part || !height || !width) return;
	for (let row = part.start.row; row <= part.end.row; row++)
		for (let col = part.start.col; col <= part.end.col; col++) {
			const r = (row - filled.start.row) % height;
			const c = (col - filled.start.col) % width;
			const cell = transpose ? cells.data[c]?.[r] : cells.data[r]?.[c];
			const format = cell?.style?.numFmt ?? 'General';
			const ranges = byFormat.get(format) ?? [];
			ranges.push({ start: { row, col }, end: { row, col } });
			byFormat.set(format, ranges);
		}
	for (const [numFmt, ranges] of byFormat) edit.session.applyStyle(edit.index, ranges, { numFmt });
}

/** Remembers what to paste until the cells move, the run ends or something else is copied. */
export function remember(state: RunState, copied: Omit<Copied, 'release'>): void {
	// Refuses now what could not be pasted later, as Excel does.
	const { edit } = take(copied);
	release(state);
	const stop = edit.session.onChange((change) => {
		if (change.kind === 'structure') release(state);
	});
	state.copied = { ...copied, release: stop };
}

/** Pastes what this run copied. */
export function pasteCopied(
	host: ClipboardHost,
	state: RunState,
	to: Place,
	request?: Paste,
): CellRange {
	const { copied } = state;
	if (!copied) throw fail('This macro has copied nothing to paste.');
	const filled = paste(host, copied, to, request);
	if (copied.cut) release(state);
	host.follow(to.sheet, filled);
	return filled;
}

export function clipboard(
	host: ClipboardHost,
	stateOf: (run: AbortSignal | undefined) => RunState,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
): Members {
	const transfer = (cut: boolean) => ({
		run([destination]: readonly VbaWireValue[], _base: unknown, run?: AbortSignal) {
			if (given(destination)) paste(host, { cut, sheet, areas }, host.place(destination));
			else remember(stateOf(run), { cut, sheet, areas });
			return TRUE;
		},
	});
	return {
		Copy: transfer(false),
		Cut: transfer(true),
		PasteSpecial: {
			run([kind, operation, skipBlanks, transpose], _base, run) {
				const [mode, numbers] = choose(code(kind, -4104), modes);
				const state = stateOf(run);
				if (state.copied?.cut) throw fail('Cells that were cut can only be pasted.');
				pasteCopied(
					host,
					state,
					{ sheet, areas },
					{
						mode,
						operation: choose(code(operation, -4142), operations),
						skipBlanks: flag(skipBlanks),
						transpose: flag(transpose),
						...(numbers && { numbers }),
					},
				);
				return TRUE;
			},
		},
	};
}
