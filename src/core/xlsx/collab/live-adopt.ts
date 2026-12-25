// Turns the open workbook into a newer version of its file in place: only what differs is written,
// as a change made by others. The worksheet objects, the cells that did not change, the way each
// sheet is viewed and the user's undo steps stay (`live-history.ts`), while the package, its parts
// and their ids come from the newer version, so a save writes what a save of that version would.
import { moveCellsRaw } from '../edit/history-refs';
import { renameSheetInFormula, shiftFormula } from '../edit/deps';
import type { SheetPart } from '../edit/history';
import { type AxisShift, shiftAddress, shiftRange } from '../edit/range-math';
import { reserveSheetIds } from '../edit/sheet-ids';
import type { EditSession } from '../edit/types';
import type { CellRange } from '../address';
import type { CellStyle, ColumnInfo, RowInfo, SheetView, Workbook, Worksheet } from '../model';
import { internStyle } from '../styles';
import { copyProjectBindings, copyProjectSource } from '../vba-source-state';
import { alike, lookOf } from './live-alike';
import { updateCells } from './live-cells';
import type { SheetRename, SheetShift, SheetUnclear } from './live-frames';
import { carrySteps } from './live-history';
import { moveViews } from './live-places';
import { detectShifts, type UnclearLines } from './live-shifts';
import { TouchedSheet } from './live-touched';

/** What moved on a sheet that was open before, for its selections and scroll positions. */
export type SheetShifts = ReadonlyMap<Worksheet, readonly AxisShift[]>;

export interface AdoptOptions {
	label?: string;
	/**
	 * The version was put together here from the user's edits and those of others. Such a file leaves
	 * the results of formulas out and asks for a full calculation, which the open workbook can do
	 * without: it has the results, and calculates what depends on a changed cell.
	 */
	isCombined?: boolean;
	/** Runs after the model changed and before anybody hears of it. */
	moved?: (shifts: SheetShifts) => void;
}

export { movePlace, moveSelection } from './live-places';
/**
 * A page with an open workbook has the reader already. Naming it here keeps the bundler from cutting
 * the reader into more files, by what this module uses of them.
 */
export { loadXlsx } from '../read/load';

type Fields = Record<string, unknown>;
const fields = (value: object) => value as Fields;

/** What a sheet keeps as XML, without the source of what the model holds. */
const kept = ({ preserved }: Worksheet) =>
	[...preserved].filter(([name]) => !name.startsWith('source:'));

/** Sheet fields that are matched on their own. */
const OWN_WAY = new Set(['rows', 'rowInfo', 'columns', 'view', 'activeNamedView']);
/** Sheet fields formulas can read. */
const CALCULATED = new Set(['name', 'tables', 'pivotTables', 'dataTables', 'carriedSheet']);
/** Workbook fields that are matched on their own, or belong to this editor alone. */
const BOOK_OWN_WAY = new Set(['sheets', 'styles', 'activeSheet', 'valuesStale', 'warnings']);
const BOOK_CALCULATED = new Set([
	'calcMode',
	'dataLinks',
	'definedNames',
	'externalLinks',
	'iterate',
]);

/**
 * Whether `next` can be taken over in place. What a session cannot follow is another default
 * format, date system or kind of package, and other macros: those need a session of their own.
 */
export function canAdopt(open: Workbook, next: Workbook): boolean {
	const [a, b] = [open.styles[0], next.styles[0]];
	const macros = ({ source, vba }: Workbook) =>
		vba?.partName === undefined ? undefined : source?.parts.get(vba.partName);
	return (
		!!a &&
		!!b &&
		lookOf(a) === lookOf(b) &&
		(open.format === next.format || (open.format === 'new' && next.format === 'xlsx')) &&
		open.date1904 === next.date1904 &&
		alike(open.vba, next.vba) &&
		alike(macros(open), macros(next)) &&
		!!open.requiresMacroCopy === !!next.requiresMacroCopy &&
		!!open.signatures === !!next.signatures
	);
}

/** Pairs each sheet of `next` with the open one it is, and those that are new with nothing. */
function matchSheets(open: Workbook, next: Workbook): Map<Worksheet, Worksheet> {
	const pairs = new Map<Worksheet, Worksheet>();
	const left = new Set(open.sheets);
	const rules: ((a: Worksheet, b: Worksheet) => boolean)[] = [
		(a, b) => a.name === b.name && a.sheetId === b.sheetId,
		(a, b) => a.partName !== undefined && a.partName === b.partName && a.sheetId === b.sheetId,
		(a, b) => a.name === b.name,
		(a, b) => a.sheetId === b.sheetId,
	];
	for (const rule of rules)
		for (const sheet of next.sheets) {
			if (pairs.has(sheet)) continue;
			for (const candidate of left) {
				if (candidate.carriedSheet !== sheet.carriedSheet || !rule(candidate, sheet)) continue;
				pairs.set(sheet, candidate);
				left.delete(candidate);
				break;
			}
		}
	return pairs;
}

/** Columns without entries that say nothing, neighbours alike as one, as different writers put it. */
function plainColumns(columns: readonly ColumnInfo[]): ColumnInfo[] {
	const out: ColumnInfo[] = [];
	for (const column of [...columns].sort((a, b) => a.min - b.min)) {
		const { min, max, ...looks } = column;
		if (!Object.values(looks).some((value) => value !== undefined && value !== false)) continue;
		const last = out.at(-1);
		if (last && last.max + 1 === min && alike(looks, { ...last, min: undefined, max: undefined }))
			last.max = max;
		else out.push({ ...column });
	}
	return out;
}

/** `value` with every cell range in it moved along; ranges that were deleted are left out. */
function moveRanges(value: unknown, shifts: readonly AxisShift[]): unknown {
	if (Array.isArray(value))
		return value.flatMap((item) => {
			const moved = moveRanges(item, shifts);
			return moved === undefined ? [] : [moved];
		});
	if (typeof value !== 'object' || value === null || Object.getPrototypeOf(value) !== PLAIN)
		return value;
	const { start, end } = value as Partial<CellRange>;
	if (typeof start?.row === 'number' && typeof end?.row === 'number') {
		let range: CellRange | undefined = { start, end };
		for (const shift of shifts) range = range && shiftRange(range, shift);
		return range;
	}
	return Object.fromEntries(
		Object.entries(value).map(([key, item]) => [key, moveRanges(item, shifts)]),
	);
}
const PLAIN: unknown = Object.prototype;

/** Reading a formula again for every shift is bounded; past it a formula counts as changed. */
const MAX_FOLLOWED = 300_000;

class Adoption {
	readonly touched = new Map<Worksheet, TouchedSheet>();
	readonly shifts = new Map<Worksheet, AxisShift[]>();
	readonly unclear: { sheet: Worksheet; lines: UnclearLines }[] = [];
	readonly renames: SheetRename[] = [];
	readonly settings = new Set<string>();
	readonly changed: { sheet: Worksheet; row: number; col: number }[] = [];
	/** The formulas others wrote, with the sheet each is on. */
	readonly formulas: { sheet: string; formula: string }[] = [];
	structural = false;
	layout = false;
	readonly #styles = new Map<number, number>();
	/** The ids of the open workbook's formats by their look, and the looks by id. */
	readonly #ids = new Map<string, number>();
	readonly #looks: string[] = [];
	readonly #names: Map<Worksheet, string>;

	constructor(
		readonly open: Workbook,
		readonly next: Workbook,
	) {
		this.#names = new Map(open.sheets.map((sheet) => [sheet, sheet.name]));
		open.styles.forEach((style, id) => {
			const look = lookOf(style);
			this.#looks.push(look);
			if (!this.#ids.has(look)) this.#ids.set(look, id);
		});
	}

	touchedOf(sheet: Worksheet): TouchedSheet {
		let touched = this.touched.get(sheet);
		if (!touched) this.touched.set(sheet, (touched = new TouchedSheet()));
		return touched;
	}

	/** The user's undo steps hold ids of the open table, so that stays and only grows. */
	readonly styleOf = (id: number | undefined): number | undefined => {
		if (!id) return undefined;
		const known = this.#styles.get(id);
		if (known !== undefined) return known || undefined;
		const style = this.next.styles[id];
		const own = style ? this.#own(style) : 0;
		this.#styles.set(id, own);
		return own || undefined;
	};

	#own(style: CellStyle): number {
		const look = lookOf(style);
		let id = this.#ids.get(look);
		if (id === undefined) {
			id = internStyle(this.open, style);
			this.#looks[id] = look;
			this.#ids.set(look, id);
		}
		return id;
	}

	/** Whether two formats of the open workbook look alike: an edit keeps the one it made. */
	readonly sameStyle = (a: number | undefined, b: number | undefined): boolean =>
		(a ?? 0) === (b ?? 0) || this.#looks[a ?? 0] === this.#looks[b ?? 0];

	#followed = 0;
	readonly #follow = (formula: string, sheet: Worksheet): string => {
		let out = formula;
		const own = this.#names.get(sheet) ?? sheet.name;
		for (const [moved, shifts] of this.shifts)
			for (const shift of shifts) {
				if (++this.#followed > MAX_FOLLOWED) return formula;
				out = shiftFormula(out, own, { sheet: this.#names.get(moved)!, ...shift });
			}
		for (const { from, to } of this.renames) out = renameSheetInFormula(out, from, to);
		return out;
	};

	/** Rows and columns first: every later comparison is of cells at the same place. */
	findShifts(sheet: Worksheet, next: Worksheet): void {
		const found: AxisShift[] = [];
		const move = (axis: 'row' | 'col') => {
			const { shifts, unclear } = detectShifts(sheet, next, axis);
			for (const lines of unclear) this.unclear.push({ sheet, lines });
			for (const shift of shifts) {
				moveCellsRaw(sheet, shift);
				found.push(shift);
			}
			return shifts.length > 0;
		};
		const hasRows = move('row');
		if (move('col') && !hasRows) move('row');
		if (!found.length) return;
		this.shifts.set(sheet, found);
		this.structural = true;
	}

	#rows(sheet: Worksheet, next: Worksheet): void {
		const touched = this.touchedOf(sheet);
		let rows = sheet.rowInfo;
		const shifts = (this.shifts.get(sheet) ?? []).filter(({ axis }) => axis === 'row');
		if (shifts.length) {
			rows = new Map();
			for (const [row, info] of sheet.rowInfo) {
				let at: number | undefined = row;
				for (const shift of shifts)
					at = at === undefined ? at : shiftAddress({ row: at, col: 0 }, shift)?.row;
				if (at !== undefined) rows.set(at, info);
			}
			sheet.rowInfo = rows;
		}
		const isHidden = (info: RowInfo | undefined) => !!info?.hidden || !!info?.filteredOut;
		const put = (row: number, info: RowInfo | undefined) => {
			const old = rows.get(row);
			// A row that says nothing is as good as one that is not there.
			if (
				this.sameStyle(old?.styleId, info?.styleId) &&
				alike({ ...old, styleId: 0 }, { ...info, styleId: 0 })
			)
				return;
			if (isHidden(old) !== isHidden(info)) this.structural = true;
			if (info) rows.set(row, info);
			else rows.delete(row);
			touched.rows.add(row);
			this.layout = true;
		};
		for (const row of [...rows.keys()]) if (!next.rowInfo.has(row)) put(row, undefined);
		for (const [row, { styleId, ...info }] of next.rowInfo) {
			const own = this.styleOf(styleId);
			put(row, own ? { ...info, styleId: own } : info);
		}
	}

	#view(sheet: Worksheet, next: SheetView): void {
		const { view } = sheet;
		const { mode, zoom, otherZooms, topLeft, selection, split } = view;
		const merged: SheetView = { ...next, mode, zoom };
		for (const [key, value] of Object.entries({ mode, otherZooms, topLeft, selection }))
			if (value === undefined) delete fields(merged)[key];
			else fields(merged)[key] = value;
		if (split && merged.split && split.x === merged.split.x && split.y === merged.split.y)
			merged.split = split;
		if (alike(view, merged)) return;
		sheet.view = merged;
		this.touchedOf(sheet).parts.add('view');
		this.layout = true;
	}

	/** Everything of a sheet but its cells. */
	parts(sheet: Worksheet, next: Worksheet): void {
		const touched = this.touchedOf(sheet);
		this.#rows(sheet, next);
		const columns = next.columns.map(({ styleId, ...column }): ColumnInfo => {
			const own = this.styleOf(styleId);
			return own ? { ...column, styleId: own } : column;
		});
		const looks = (list: readonly ColumnInfo[]) =>
			plainColumns(list).map((column) => ({
				...column,
				styleId: this.#looks[column.styleId ?? 0],
			}));
		if (!alike(looks(sheet.columns), looks(columns))) {
			sheet.columns = columns;
			touched.parts.add('columns');
			this.layout = true;
		}
		this.#view(sheet, next.view);
		const [to, from] = [fields(sheet), fields(next)];
		const shifts = this.shifts.get(sheet);
		for (const key of new Set([...Object.keys(to), ...Object.keys(from)])) {
			if (OWN_WAY.has(key) || alike(to[key], from[key])) continue;
			const before = kept(sheet);
			// It only moved with its cells.
			const isMoved = !!shifts && alike(moveRanges(to[key], shifts), from[key]);
			if (from[key] === undefined) delete to[key];
			else to[key] = from[key];
			if (!isMoved && !(key === 'preserved' && alike(kept(sheet), before)))
				touched.parts.add(key as SheetPart);
			this.layout = true;
			if (CALCULATED.has(key)) this.structural = true;
		}
	}

	cells(sheet: Worksheet, next: Worksheet): void {
		updateCells(sheet, next, {
			styleOf: this.styleOf,
			sameStyle: this.sameStyle,
			follow: this.#follow,
			touched: this.touchedOf(sheet),
			changed: (row, col, formula) => {
				this.changed.push({ sheet, row, col });
				if (formula !== undefined) this.formulas.push({ sheet: next.name, formula });
			},
		});
	}

	/** Takes a sheet others added, with its formats numbered as here. */
	added(next: Worksheet): Worksheet {
		for (const cells of next.rows.values())
			for (const cell of cells.values()) {
				this.#restyle(cell);
				if (cell.formula) this.formulas.push({ sheet: next.name, formula: cell.formula });
			}
		for (const info of next.rowInfo.values()) this.#restyle(info);
		for (const column of next.columns) this.#restyle(column);
		return next;
	}

	#restyle(entry: { styleId?: number }): void {
		const own = this.styleOf(entry.styleId);
		if (own) entry.styleId = own;
		else delete entry.styleId;
	}

	/** Whether a user could notice anything of it. */
	get isNew(): boolean {
		return (
			this.structural ||
			this.changed.length > 0 ||
			[...this.touched.values()].some(({ rows, parts }) => rows.size + parts.size > 0) ||
			[...this.settings].some((key) => key !== 'properties')
		);
	}

	/** What others wrote, or with rows they moved: every formula, since each can read another range. */
	writtenFormulas(): { sheet: string; formula: string }[] {
		const { definedNames, sheets } = this.open;
		const isAll = this.shifts.size > 0;
		const out = isAll ? [] : this.formulas;
		if (isAll)
			for (const { name, rows } of sheets)
				for (const cells of rows.values())
					for (const { formula } of cells.values())
						if (formula !== undefined) out.push({ sheet: name, formula });
		if (isAll || this.settings.has('definedNames'))
			for (const { formula } of definedNames) out.push({ sheet: '', formula });
		return out;
	}

	book(): void {
		const [to, from] = [fields(this.open), fields(this.next)];
		for (const key of new Set([...Object.keys(to), ...Object.keys(from)])) {
			if (BOOK_OWN_WAY.has(key)) continue;
			if (key !== 'source' && alike(to[key], from[key])) continue;
			if (from[key] === undefined) delete to[key];
			else to[key] = from[key];
			if (key === 'source') continue;
			this.settings.add(key);
			if (BOOK_CALCULATED.has(key)) this.structural = true;
			else if (key !== 'properties') this.layout = true;
		}
		this.open.warnings = [...new Set([...this.open.warnings, ...this.next.warnings])];
	}
}

const shiftList = (shifts: ReadonlyMap<Worksheet, readonly AxisShift[]>, before: Worksheet[]) =>
	[...shifts].flatMap(([sheet, list]): SheetShift[] =>
		list.map((shift) => ({ sheet: before.indexOf(sheet), shift })),
	);

/**
 * Makes the workbook of `session` the newer version `next` of its file, which is used up by it.
 * False when it says nothing new: at most the document properties differ. Throws when it cannot (`canAdopt`), before anything changed.
 */
export function adoptWorkbook(
	session: EditSession,
	next: Workbook,
	{ label = 'Remote change', isCombined = false, moved }: AdoptOptions = {},
): boolean {
	const { workbook } = session;
	/** The steps name rows as the user sorted or filtered them for themselves. */
	const isPersonal = workbook.sheets.some((sheet) => sheet.activeNamedView);
	if (!canAdopt(workbook, next)) throw new Error('This version needs a session of its own.');
	if (isCombined) delete next.fullCalcOnLoad;
	let isNew = false;
	session.applyExternal(() => {
		const adoption = new Adoption(workbook, next);
		const before = [...workbook.sheets];
		const names = before.map(({ name }) => name);
		const shown = before[workbook.activeSheet];
		const pairs = matchSheets(workbook, next);
		const oldNames = new Set(names);
		let isNamingLost = pairs.size < before.length;
		for (const [sheet, open] of pairs) {
			if (sheet.name === open.name) continue;
			adoption.renames.push({ from: open.name, to: sheet.name });
			// Two sheets that swapped names cannot be followed one after the other.
			if (oldNames.has(sheet.name)) isNamingLost = true;
		}
		const tables = ({ sheets }: Workbook) =>
			sheets.flatMap((sheet) => sheet.tables.map(({ name }) => name)).sort();
		if (!alike(tables(workbook), tables(next))) isNamingLost = true;
		for (const [sheet, open] of pairs) adoption.findShifts(open, sheet);
		for (const [sheet, open] of pairs) adoption.cells(open, sheet);
		for (const [sheet, open] of pairs) {
			moveViews(open, adoption.shifts.get(open) ?? []);
			adoption.parts(open, sheet);
		}
		const sheets = next.sheets.map((sheet) => pairs.get(sheet) ?? adoption.added(sheet));
		if (sheets.length !== before.length || sheets.some((sheet, i) => sheet !== before[i])) {
			workbook.sheets.splice(0, workbook.sheets.length, ...sheets);
			adoption.structural = true;
		}
		adoption.book();
		workbook.activeSheet = Math.max(0, shown ? sheets.indexOf(shown) : 0);
		reserveSheetIds(workbook);
		copyProjectSource(next, workbook);
		copyProjectBindings(next, workbook);
		moved?.(adoption.shifts);
		const none = new TouchedSheet();
		const version = {
			shifts: shiftList(adoption.shifts, before),
			unclear: adoption.unclear.map(({ sheet, lines }): SheetUnclear => ({
				sheet: before.indexOf(sheet),
				lines,
			})),
			names,
			renames: adoption.renames,
			indexOf: (index: number) => {
				const at = before[index] ? sheets.indexOf(before[index]) : -1;
				return at < 0 ? undefined : at;
			},
			touched: (index: number) => adoption.touched.get(before[index]!) ?? none,
			settings: adoption.settings,
			formulas: adoption.writtenFormulas(),
			isNamingLost,
			hasSlicers: !!workbook.slicers,
		};
		const isStructural = adoption.structural || !!next.fullCalcOnLoad;
		isNew = adoption.isNew;
		return {
			label,
			structural: isStructural,
			layout: adoption.layout,
			sheets: [...new Set(adoption.changed.map(({ sheet }) => sheets.indexOf(sheet)))],
			cells: isStructural
				? []
				: adoption.changed.map(({ sheet, row, col }) => ({
						sheet: sheets.indexOf(sheet),
						row,
						col,
					})),
			follow: (steps, isUndone) => {
				if (isPersonal) steps.length = 0;
				else carrySteps(steps, isUndone, version);
			},
		};
	});
	return isNew;
}
