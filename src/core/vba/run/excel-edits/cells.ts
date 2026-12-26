// Insert, Delete and Clear: cells that move or go away.
import { MAX_COL, MAX_ROW, rangesIntersect, type CellRange } from '../../../xlsx/address';
import type { ClearWhat } from '../../../xlsx/edit/types';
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
	open,
	permit,
	permitCells,
	permitMerges,
	rowsIn,
	together,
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
		if (contents) permitCells(edit, parts);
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
			run: (_args, base) => (isLarge(open(sheet), areas) ? all() : (base(), TRUE)),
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
				permitCells(
					edit,
					areas.flatMap((area) => visited(edit, area) ?? []),
				);
				together(edit, () => {
					for (const { area, up } of list)
						edit.session.deleteCellsShift(edit.index, area, up ? 'up' : 'left');
				});
				release(stateOf(run));
				host.changed(sheet, areas, true);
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
