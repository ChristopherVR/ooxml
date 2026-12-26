// Insert, Delete and Clear: cells that move or go away.
import { MAX_COL, MAX_ROW, rangesIntersect, type CellRange } from '../../../xlsx/address';
import { shiftUpDeletesRows } from '../../../xlsx/edit/cell-shift';
import type { ClearWhat } from '../../../xlsx/edit/types';
import type { Worksheet } from '../../../xlsx/model';
import type { ExcelSheetEdit } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostMember } from '../protocol';
import type { VbaWireValue } from '../wire';
import { code, given, TRUE, unsupported } from './arguments';
import { bandOf, paste, type ClipboardHost } from './clipboard';
import { columnStyle, dress, exactly } from './dress';
import {
	bounded,
	colsIn,
	fail,
	isLarge,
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
import { method, type Member, type Members } from './members';
import { release, type RunState } from './run-state';

export const cellConstants = {
	xlShiftDown: -4121,
	xlShiftToRight: -4161,
	xlShiftUp: -4162,
	xlShiftToLeft: -4159,
	xlFormatFromLeftOrAbove: 0,
	xlFormatFromRightOrBelow: 1,
};

export const cellMembers: VbaHostMember[] = [
	method('Insert', 'Shift CopyOrigin'),
	method('Delete', 'Shift'),
	method('Clear'),
	method('ClearContents'),
	method('ClearComments'),
	method('ClearNotes'),
	method('ClearHyperlinks'),
];

/** Whether the cells move down or up instead of sideways. Whole rows and columns have no choice. */
function vertical(area: CellRange, shift: VbaWireValue | undefined, codes: [number, number]) {
	if (wholeRows(area)) return true;
	if (wholeColumns(area)) return false;
	if (!given(shift)) return rowsIn(area) <= colsIn(area);
	const asked = code(shift);
	if (!codes.includes(asked)) throw new VbaHostError(1004);
	return asked === codes[0];
}

/** The areas from the bottom right up, so that moving one leaves the others where they are. */
function ordered(areas: readonly CellRange[]): CellRange[] {
	areas.forEach((area, i) => {
		if (areas.slice(i + 1).some((other) => rangesIntersect(area, other)))
			throw fail('This command cannot be used on overlapping selections.');
	});
	return [...areas].sort((a, b) => b.start.row - a.start.row || b.start.col - a.start.col);
}

/**
 * The deletes to make, with those that take the same rows joined: while a filter is on, moving cells
 * up deletes whole rows, and `C5,E5` deletes row 5 once (`excel-filter-shift-up-objects.json`).
 */
function joined(
	sheet: Worksheet,
	list: readonly { area: CellRange; up: boolean }[],
): { area: CellRange; up: boolean }[] {
	const out: { area: CellRange; up: boolean }[] = [];
	for (const { area, up } of list) {
		let { start, end } = area;
		// The list runs up the sheet, so one area can reach several of those below it.
		if (up && shiftUpDeletesRows(sheet, area))
			for (let last = out.at(-1); last?.up && end.row >= last.area.start.row; last = out.at(-1)) {
				start = { row: start.row, col: Math.min(start.col, last.area.start.col) };
				end = {
					row: Math.max(end.row, last.area.end.row),
					col: Math.max(end.col, last.area.end.col),
				};
				out.pop();
			}
		out.push({ area: { start, end }, up });
	}
	return out;
}

/** Where cells are after `area` was inserted before them, or undefined when it cuts them. */
function moved(source: CellRange, area: CellRange, down: boolean): CellRange | undefined {
	const [along, across] = down ? (['row', 'col'] as const) : (['col', 'row'] as const);
	const count = area.end[along] - area.start[along] + 1;
	const apart = source.end[across] < area.start[across] || source.start[across] > area.end[across];
	if (apart || source.end[along] < area.start[along]) return source;
	if (
		source.start[along] < area.start[along] ||
		source.start[across] < area.start[across] ||
		source.end[across] > area.end[across]
	)
		return undefined;
	// Columns and rows that span the sheet stay whole.
	const shift = ({ row, col }: CellRange['start']) =>
		down ? { row: row + count, col } : { row, col: col + count };
	return { start: shift(source.start), end: shift(source.end) };
}

/** Inserted rows and columns take the formats before them: that work counts like any other. */
function insertable({ sheet }: ExcelSheetEdit, areas: readonly CellRange[]): void {
	let rows = 0;
	let made = 0;
	for (const area of areas) {
		if (wholeRows(area)) {
			rows += rowsIn(area);
			for (const cell of sheet.rows.get(area.start.row - 1)?.values() ?? [])
				if (cell.styleId) made += rowsIn(area);
		} else if (wholeColumns(area))
			for (const cells of sheet.rows.values())
				if (cells.get(area.start.col - 1)?.styleId) made += colsIn(area);
	}
	if (rows > MAX_ROWS || made > MAX_CELLS) throw fail(TOO_LARGE);
}

function insertOne(edit: ExcelSheetEdit, area: CellRange, down: boolean, below: boolean): void {
	const whole = down ? wholeRows(area) : wholeColumns(area);
	const count = down ? rowsIn(area) : colsIn(area);
	edit.session.insertCellsShift(edit.index, area, down ? 'down' : 'right');
	const axis = down ? 'row' : 'col';
	const line = below ? area.start[axis] + count : area.start[axis] - 1;
	// Whole rows and columns already follow the ones before them.
	if ((below || !whole) && line >= 0 && line <= (down ? MAX_ROW : MAX_COL))
		dress(edit, area, axis, line);
}

export function cells(
	host: ClipboardHost,
	stateOf: (run: AbortSignal | undefined) => RunState,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
): Members {
	/** Insert while cells are copied inserts those cells, as the editor's command of that name does. */
	const insertCopied = (state: RunState, shift: VbaWireValue | undefined) => {
		const copied = state.copied!;
		const [target] = areas;
		const [source] = copied.areas;
		if (copied.cut) throw unsupported('Range.Insert of cut cells');
		if (!target || !source || areas.length > 1 || copied.areas.length > 1)
			throw new VbaHostError(1004);
		const edit = open(sheet);
		const from = open(copied.sheet);
		if (from.session !== edit.session) throw unsupported('Copying between two workbooks');
		let area: CellRange;
		if (wholeRows(source)) area = bandOf(target.start.row, rowsIn(source), false);
		else if (wholeColumns(source)) area = bandOf(target.start.col, colsIn(source), true);
		else {
			if (wholeRows(target) || wholeColumns(target)) throw new VbaHostError(1004);
			area = {
				start: target.start,
				end: {
					row: target.start.row + rowsIn(source) - 1,
					col: target.start.col + colsIn(source) - 1,
				},
			};
		}
		if (area.end.row > MAX_ROW || area.end.col > MAX_COL) throw new VbaHostError(1004);
		const down = vertical(area, shift, [-4121, -4161]);
		permit(edit, insertRight(area));
		bounded(edit, [area]);
		insertable(edit, [area]);
		const after = from.index === edit.index ? moved(source, area, down) : source;
		if (!after) throw fail('Copied cells cannot be inserted into themselves.');
		together(edit, () => {
			insertOne(edit, area, down, false);
			paste(host, { cut: false, sheet: copied.sheet, areas: [after] }, { sheet, areas: [area] });
		});
		release(state);
	};
	const clear = (what: ClearWhat, action?: string) => () => {
		const edit = open(sheet);
		const parts = areas.flatMap((area) => visited(edit, area) ?? []);
		const contents = what === 'all' || what === 'contents';
		bounded(edit, areas);
		if (what !== 'contents') permit(edit, action);
		if (contents || what === 'formats') permitCells(edit, parts);
		if (contents || what === 'formats') permitMerges(edit, areas);
		together(edit, () => {
			for (const area of areas) {
				edit.session.clearRange(edit.index, area, what);
				if (what === 'all' || what === 'formats') plain(edit, area);
			}
		});
		if (contents || what === 'formats') host.changed(sheet, areas);
		return TRUE;
	};
	/** What the base host does for a few cells, and `clear` for whole rows and columns. */
	const large = (what: ClearWhat): Member => {
		const all = clear(what, 'formatCells');
		return {
			run(_args, base) {
				const edit = open(sheet);
				if (isLarge(edit, areas)) return all();
				// Excel clears no format of a locked cell, even where the sheet allows formats.
				if (what === 'formats') permitCells(edit, areas);
				base();
				return TRUE;
			},
		};
	};
	return {
		Insert: {
			run([shift, origin], _base, run) {
				const state = stateOf(run);
				if (state.copied) {
					insertCopied(state, shift);
					return TRUE;
				}
				const below = code(origin, 0);
				if (below !== 0 && below !== 1) throw new VbaHostError(1004);
				const edit = open(sheet);
				const list = ordered(areas).map((area) => {
					permit(edit, insertRight(area));
					return { area, down: vertical(area, shift, [-4121, -4161]) };
				});
				bounded(edit, areas);
				insertable(edit, areas);
				together(edit, () => {
					for (const { area, down } of list) insertOne(edit, area, down, below === 1);
				});
				// One Change for each area, as in Excel, while a reply can carry them.
				if (list.length > 4) host.changed(sheet, areas, true);
				else for (const { area } of list) host.changed(sheet, [area], true);
				return TRUE;
			},
		},
		Delete: {
			run([shift], _base, run) {
				const edit = open(sheet);
				const list = ordered(areas).map((area) => {
					permit(
						edit,
						wholeRows(area) ? 'deleteRows' : wholeColumns(area) ? 'deleteColumns' : undefined,
					);
					return { area, up: vertical(area, shift, [-4162, -4159]) };
				});
				bounded(edit, areas);
				// A protected sheet lets only rows and columns of unlocked cells go.
				permitCells(edit, [
					...areas.flatMap((area) => visited(edit, area) ?? []),
					...areas.flatMap((area) => farEnd(area) ?? []),
				]);
				together(edit, () => {
					for (const { area, up } of joined(edit.sheet, list))
						edit.session.deleteCellsShift(edit.index, area, up ? 'up' : 'left');
				});
				release(stateOf(run));
				host.removed(sheet, areas);
				return TRUE;
			},
		},
		Clear: { run: clear('all', 'formatCells') },
		ClearContents: large('contents'),
		ClearFormats: large('formats'),
		ClearComments: { run: clear('comments', 'objects') },
		ClearNotes: { run: clear('comments', 'objects') },
		ClearHyperlinks: { run: clear('hyperlinks', 'insertHyperlinks') },
	};
}

/** The last cells of whole rows or columns, which have no cell of their own but may be locked. */
const farEnd = (area: CellRange): CellRange | undefined =>
	wholeRows(area)
		? { ...area, start: { row: area.start.row, col: MAX_COL } }
		: wholeColumns(area)
			? { ...area, start: { row: MAX_ROW, col: area.start.col } }
			: undefined;

const insertRight = (area: CellRange): string | undefined =>
	wholeRows(area) ? 'insertRows' : wholeColumns(area) ? 'insertColumns' : undefined;

/** Clearing whole rows and columns also clears the format they have as a whole. */
function plain(edit: ExcelSheetEdit, area: CellRange): void {
	const { sheet, session, index, book } = edit;
	const bands: CellRange[] = [];
	if (wholeColumns(area)) {
		for (let col = area.start.col; col <= area.end.col; col++)
			if (columnStyle(edit, col)) bands.push(bandOf(col, 1, true));
	} else if (wholeRows(area))
		for (const [row, info] of sheet.rowInfo)
			if (info.styleId && row >= area.start.row && row <= area.end.row)
				bands.push(bandOf(row, 1, false));
	if (bands.length) session.applyStyle(index, bands, exactly(book.styles[0]!));
}
