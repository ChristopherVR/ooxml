// The checks every recorded edit starts with, and the bounds on the work of one call. The edit
// itself always is a command of the workbook's session, which owns undo, history and recalculation.
import {
	MAX_COL,
	MAX_ROW,
	rangeContains,
	rangesIntersect,
	rangeSize,
	type CellRange,
} from '../../../xlsx/address';
import { usedRange } from '../../../xlsx/cells';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import type { StylePatch } from '../../../xlsx/styles';
import type { CellStyle } from '../../../xlsx/model';
import type { ExcelSheetEdit } from '../excel-extras';
import { UNSET } from '../excel-font-values';
import { MAX_RANGE_ITEMS } from '../excel-values';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';

/** The most cells one call formats, copies, sorts or fills. */
export const MAX_CELLS = 100_000;
/** The most rows one call sizes, hides or formats as whole rows. */
export const MAX_ROWS = 20_000;

export const fail = (description: string): VbaHostError => new VbaHostError(1004, description);

export const TOO_LARGE = 'The range is too large for one macro call.';
const PROTECTED = 'The sheet is protected.';

/** Runs an edit; a command that refuses it becomes run-time error 1004 with its reason. */
export function attempt<T>(edit: () => T): T {
	try {
		return edit();
	} catch (error) {
		if (error instanceof VbaHostError) throw error;
		throw fail(error instanceof Error ? error.message : String(error));
	}
}

export function open(sheet: VbaWorksheetPort): ExcelSheetEdit {
	if (!sheet.edit) throw new VbaHostError(438);
	return sheet.edit();
}

/** Several commands as one undo step, all undone when one of them fails. */
export const together = (edit: ExcelSheetEdit, apply: () => void): void =>
	attempt(() => edit.session.batch('VBA', apply));

export const wholeColumns = ({ start, end }: CellRange): boolean =>
	start.row === 0 && end.row === MAX_ROW;
export const wholeRows = ({ start, end }: CellRange): boolean =>
	start.col === 0 && end.col === MAX_COL;
export const cellOf = (row: number, col: number): CellRange => ({
	start: { row, col },
	end: { row, col },
});
export const rowsIn = ({ start, end }: CellRange): number => end.row - start.row + 1;
export const colsIn = ({ start, end }: CellRange): number => end.col - start.col + 1;
export const meet = (a: CellRange, b: CellRange | undefined): CellRange | undefined =>
	b && rangesIntersect(a, b)
		? {
				start: { row: Math.max(a.start.row, b.start.row), col: Math.max(a.start.col, b.start.col) },
				end: { row: Math.min(a.end.row, b.end.row), col: Math.min(a.end.col, b.end.col) },
			}
		: undefined;

/**
 * Refuses a sheet protection that does not allow `action`, one of the names `sheetProtection`
 * stores (`formatCells`, `insertRows`); without one, any protection.
 */
export function permit({ sheet }: ExcelSheetEdit, action?: string): void {
	if (sheet.protection?.sheet && !(action && sheet.protection.allow?.includes(action)))
		throw fail(PROTECTED);
}

/** On a protected sheet, cells may only change while every one of them is unlocked. */
export function permitCells({ sheet, book }: ExcelSheetEdit, areas: readonly CellRange[]): void {
	if (!sheet.protection?.sheet) return;
	const unlocked = (id: number) => book.styles[id]?.protection?.locked === false;
	let probes = MAX_CELLS;
	for (const { start, end } of areas)
		for (let row = start.row; row <= end.row; row++)
			for (let col = start.col; col <= end.col; col++)
				if (--probes < 0 || !unlocked(effectiveStyleId(sheet, row, col))) throw fail(PROTECTED);
}

/** Excel changes no part of a merged cell. */
export function permitMerges({ sheet }: ExcelSheetEdit, areas: readonly CellRange[]): void {
	for (const area of areas)
		for (const merge of sheet.merges)
			if (
				rangesIntersect(merge, area) &&
				!(rangeContains(area, merge.start) && rangeContains(area, merge.end))
			)
				throw fail('A part of a merged cell cannot be changed.');
}

/** The cells a call visits: a whole row or column stops at the used area, others count in full. */
export function visited(edit: ExcelSheetEdit, area: CellRange): CellRange | undefined {
	return wholeColumns(area) || wholeRows(area) ? meet(area, usedRange(edit.sheet)) : area;
}

/**
 * The cells a command that starts from the first line reads: a whole row or column begins at the
 * edge of the sheet, blank or not, and ends with the used area. The other direction stays in full.
 */
export function fromEdge(edit: ExcelSheetEdit, area: CellRange): CellRange | undefined {
	const columns = wholeColumns(area);
	const rows = wholeRows(area);
	if (!columns && !rows) return area;
	const used = usedRange(edit.sheet);
	if (!used) return undefined;
	const row = columns ? used.end.row : area.end.row;
	const col = rows ? used.end.col : area.end.col;
	const part = { start: area.start, end: { row, col } };
	if (rangeSize(part) > MAX_CELLS) throw fail(TOO_LARGE);
	return part;
}

/** Refuses areas whose cells are more than one call may visit. */
export function bounded(edit: ExcelSheetEdit, areas: readonly CellRange[]): void {
	let cells = 0;
	for (const area of areas) {
		const part = visited(edit, area);
		if (part) cells += rangeSize(part);
	}
	if (cells > MAX_CELLS) throw fail(TOO_LARGE);
}

/** Whether an area is beyond what the base host visits, so that it takes the way for whole bands. */
export function isLarge(edit: ExcelSheetEdit, areas: readonly CellRange[]): boolean {
	if (areas.reduce((sum, area) => sum + rangeSize(area), 0) <= MAX_RANGE_ITEMS) return false;
	bounded(edit, areas);
	return true;
}

/** Refuses areas that are more than one call may format. */
export function formattable(edit: ExcelSheetEdit, areas: readonly CellRange[]): void {
	permit(edit, 'formatCells');
	bounded(edit, areas);
	let rows = 0;
	for (const area of areas) if (wholeRows(area) && !wholeColumns(area)) rows += rowsIn(area);
	if (rows > MAX_ROWS) throw fail(TOO_LARGE);
}

/** The same change for every cell. A whole row or column takes it as its own format. */
export function format(edit: ExcelSheetEdit, areas: readonly CellRange[], patch: StylePatch): void {
	formattable(edit, areas);
	attempt(() => edit.session.applyStyle(edit.index, [...areas], patch));
}

interface FormatStep {
	readonly ranges: CellRange[];
	readonly patch: StylePatch | undefined;
	readonly key: string;
}

/** What `change` asks of the cells as they are now, to apply in this order. */
function stepsFor(
	edit: ExcelSheetEdit,
	areas: readonly CellRange[],
	change: (style: CellStyle) => StylePatch | undefined,
): FormatStep[] {
	const { sheet, book } = edit;
	const steps: FormatStep[] = [];
	const memo = new Map<number, { patch: StylePatch | undefined; key: string }>();
	const add = (id: number, range: CellRange, from = 0) => {
		let made = memo.get(id);
		if (!made) {
			const patch = change(book.styles[id] ?? book.styles[0]!);
			// A cleared key counts: JSON would drop it.
			const key = JSON.stringify(patch ?? null, (_key, value: unknown) => value ?? null);
			memo.set(id, (made = { patch, key }));
		}
		const { key } = made;
		const same = steps.findIndex((step, i) => i >= from && step.key === key);
		if (same < 0) steps.push({ ranges: [range], ...made });
		else steps[same]!.ranges.push(range);
	};
	for (const area of areas) {
		const { start, end } = area;
		const columns = wholeColumns(area);
		if (columns) {
			// Columns without a format of their own have the workbook's.
			let next = start.col;
			const band = (from: number, to: number) => ({
				start: { row: 0, col: from },
				end: { row: MAX_ROW, col: to },
			});
			for (const info of [...sheet.columns].sort((a, b) => a.min - b.min)) {
				const from = Math.max(info.min, next);
				const to = Math.min(info.max, end.col);
				if (from > to) continue;
				if (from > next) add(0, band(next, from - 1));
				add(info.styleId ?? 0, band(from, to));
				next = to + 1;
			}
			if (next <= end.col) add(0, band(next, end.col));
		} else if (wholeRows(area))
			for (let row = start.row; row <= end.row; row++)
				add(sheet.rowInfo.get(row)?.styleId ?? 0, {
					start: { row, col: 0 },
					end: { row, col: MAX_COL },
				});
		const part = visited(edit, area);
		if (!part) continue;
		const banded = part !== area;
		const after = banded ? steps.length : 0;
		for (let row = part.start.row; row <= part.end.row; row++) {
			const cells = sheet.rows.get(row);
			// An empty cell of a band follows the band, unless its row has a format of its own.
			const follows = banded && !(columns && sheet.rowInfo.get(row)?.styleId);
			const styleOf = (col: number) =>
				col > part.end.col || (follows && !cells?.has(col))
					? -1
					: effectiveStyleId(sheet, row, col);
			let from = part.start.col;
			let id = styleOf(from);
			for (let col = from + 1; col <= part.end.col + 1; col++) {
				const next = styleOf(col);
				if (next === id) continue;
				if (id >= 0) add(id, { start: { row, col: from }, end: { row, col: col - 1 } }, after);
				[from, id] = [col, next];
			}
		}
	}
	return steps;
}

/**
 * A change that depends on the format a cell has; undefined leaves the cell alone. Cells of one
 * format change together: first the columns or rows as a whole, then the cells that differ.
 */
export function formatEach(
	edit: ExcelSheetEdit,
	areas: readonly CellRange[],
	change: (style: CellStyle) => StylePatch | undefined,
): void {
	formattable(edit, areas);
	const { session, index } = edit;
	const steps = stepsFor(edit, areas, change);
	// Every cell takes the same change, so the bands alone say it.
	if (new Set(steps.map((step) => step.key)).size < 2) {
		const patch = steps[0]?.patch;
		if (patch) attempt(() => session.applyStyle(index, [...areas], patch));
		return;
	}
	together(edit, () => {
		for (const { ranges, patch } of steps) if (patch) session.applyStyle(index, ranges, patch);
	});
}

/**
 * Runs an edit that brings formats of its own. On a protected sheet the cells stay as locked and
 * as hidden as they were, as in Excel: no format may open a cell the user locked.
 */
export function keepProtection(
	edit: ExcelSheetEdit,
	areas: readonly CellRange[],
	apply: () => void,
): void {
	const { sheet, session, index } = edit;
	if (!sheet.protection?.sheet) return apply();
	const before = stepsFor(edit, areas, ({ protection }) => ({
		protection: { locked: protection?.locked ?? UNSET, hidden: protection?.hidden ?? UNSET },
	}));
	apply();
	for (const { ranges, patch } of before) if (patch) session.applyStyle(index, ranges, patch);
}
