// Column widths, row heights, hidden rows and columns, and AutoFit. Excel counts a width in
// characters without the padding of the cell, which the file's width includes.
import { MAX_COL, MAX_ROW, type CellRange } from '../../../xlsx/address';
import {
	charactersToColumnWidth,
	pixelsToColumnWidth,
	columnWidthToPixels,
	defaultColumnPixels,
	pixelsToCharacters,
} from '../../../xlsx/layout/units';
import { usedRange } from '../../../xlsx/cells';
import type { Worksheet } from '../../../xlsx/model';
import type { ExcelEditOwner, ExcelBookEdits } from '../excel-extras';
import { numeric } from '../excel-format-values';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostMember } from '../protocol';
import type { VbaWireValue } from '../wire';
import { boolean, double, flag, NULL, TRUE } from './arguments';
import {
	attempt,
	fail,
	MAX_ROWS,
	meet,
	open,
	permit,
	together,
	TOO_LARGE,
	wholeColumns,
	wholeRows,
} from './edit';
import { method, properties, type Members } from './members';

/** The most stored cells an AutoFit measures. */
const MAX_FIT = 200_000;

export const sizeMembers: VbaHostMember[] = [
	...properties('ColumnWidth RowHeight Hidden'),
	method('AutoFit'),
];

type Axis = 'row' | 'col';

/** The rows or columns some areas touch, in order and once each. */
function lines(areas: readonly CellRange[], axis: Axis): number[] {
	const found = new Set<number>();
	for (const { start, end } of areas) {
		if (axis === 'row' && end.row - start.row >= MAX_ROWS) throw fail(TOO_LARGE);
		for (let i = start[axis]; i <= end[axis]; i++) found.add(i);
		if (found.size > MAX_ROWS) throw fail(TOO_LARGE);
	}
	return [...found].sort((a, b) => a - b);
}

/** One value for all of them, or undefined when they differ. */
function common<T>(items: Iterable<T>): T | undefined {
	const [first, ...others] = new Set(items);
	return others.length ? undefined : first;
}

function columnWidth(sheet: Worksheet, col: number): number {
	const info = sheet.columns.find(({ min, max }) => col >= min && col <= max);
	if (info?.hidden) return 0;
	return pixelsToCharacters(
		info?.width === undefined
			? defaultColumnPixels(sheet.defaultColWidth, undefined, sheet.format?.baseColWidth)
			: columnWidthToPixels(info.width),
	);
}

/** Whether all, none or some (undefined) of the rows or columns are hidden. */
function hiddenIn(sheet: Worksheet, areas: readonly CellRange[], axis: Axis): boolean | undefined {
	let hidden = 0;
	let total = 0;
	for (const { start, end } of areas) {
		total += end[axis] - start[axis] + 1;
		if (axis === 'row') {
			for (const [row, info] of sheet.rowInfo)
				if (info.hidden && row >= start.row && row <= end.row) hidden++;
		} else
			for (const info of sheet.columns)
				if (info.hidden)
					hidden += Math.max(0, Math.min(info.max, end.col) - Math.max(info.min, start.col) + 1);
	}
	return hidden === 0 ? false : hidden === total ? true : undefined;
}

export function sizes(
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	unit: ExcelEditOwner['unit'],
	host: ExcelBookEdits | undefined,
): Members {
	/** Hiding and fitting need rows or columns, not cells. */
	const axis = (): Axis => {
		if (unit === 'row' || areas.every(wholeRows)) return 'row';
		if (unit === 'column' || areas.every(wholeColumns)) return 'col';
		throw new VbaHostError(1004);
	};
	const reads = (value: number | undefined): VbaWireValue =>
		value === undefined ? NULL : double(value);
	return {
		ColumnWidth: {
			get() {
				const model = open(sheet).sheet;
				return reads(common(lines(areas, 'col').map((col) => columnWidth(model, col))));
			},
			let(value) {
				const width = numeric(value);
				if (!(width >= 0 && width <= 255)) throw new VbaHostError(1004);
				const edit = open(sheet);
				permit(edit, 'formatColumns');
				const cols = lines(areas, 'col');
				attempt(() =>
					width === 0
						? edit.session.setHidden(edit.index, 'col', cols, true)
						: edit.session.setColumnWidth(
								edit.index,
								cols,
								// Excel keeps whole pixels: 12.5 becomes 12.57.
								width < 1
									? charactersToColumnWidth(width)
									: Math.min(255, pixelsToColumnWidth(Math.round(width * 7 + 5))),
							),
				);
			},
		},
		RowHeight: {
			get() {
				const model = open(sheet).sheet;
				let rows = 0;
				const seen = new Set<number>();
				for (const { start, end } of areas) {
					rows += end.row - start.row + 1;
					for (const [row, info] of model.rowInfo)
						if (row >= start.row && row <= end.row) {
							rows--;
							seen.add(info.hidden ? 0 : (info.height ?? model.defaultRowHeight));
						}
				}
				if (rows > 0) seen.add(model.defaultRowHeight);
				return reads(common(seen));
			},
			let(value) {
				const height = numeric(value);
				if (!(height >= 0 && height <= 409.5)) throw new VbaHostError(1004);
				const edit = open(sheet);
				permit(edit, 'formatRows');
				const rows = lines(areas, 'row');
				attempt(() =>
					height === 0
						? edit.session.setHidden(edit.index, 'row', rows, true)
						: edit.session.setRowHeight(edit.index, rows, Math.round(height * 4) / 4),
				);
			},
		},
		Hidden: {
			get() {
				const hidden = hiddenIn(open(sheet).sheet, areas, axis());
				return hidden === undefined ? NULL : boolean(hidden);
			},
			let(value) {
				const along = axis();
				const hide = flag(value);
				const edit = open(sheet);
				permit(edit, along === 'row' ? 'formatRows' : 'formatColumns');
				// Showing every row again must not visit a million of them.
				const stored = usedInfo(edit.sheet, areas);
				const targets = along === 'row' && !hide ? stored : lines(areas, along);
				if (targets.length) attempt(() => edit.session.setHidden(edit.index, along, targets, hide));
			},
		},
		AutoFit: {
			run() {
				const along = axis();
				const edit = open(sheet);
				permit(edit, along === 'row' ? 'formatRows' : 'formatColumns');
				// Empty rows and columns keep their size.
				const used = usedRange(edit.sheet);
				const whole = areas.map(({ start, end }) =>
					along === 'row'
						? { start: { row: start.row, col: 0 }, end: { row: end.row, col: MAX_COL } }
						: { start: { row: 0, col: start.col }, end: { row: MAX_ROW, col: end.col } },
				);
				const parts = whole.flatMap((area) => meet(area, used) ?? []);
				const targets = lines(parts, along);
				let cells = 0;
				const filled = new Set<number>();
				for (const [row, line] of edit.sheet.rows) {
					if (along === 'row') {
						if (line.size) filled.add(row);
					} else for (const col of line.keys()) filled.add(col);
					cells += line.size;
				}
				if (cells > MAX_FIT) throw fail(TOO_LARGE);
				const fitted = targets.filter((i) => filled.has(i));
				if (fitted.length)
					together(edit, () =>
						along === 'row'
							? edit.session.setRowHeight(edit.index, fitted, 'auto')
							: edit.session.setColumnWidth(edit.index, fitted, 'auto', host?.measure),
					);
				return TRUE;
			},
		},
	};
}

/** The rows with stored sizes: only they can be hidden. */
function usedInfo(sheet: Worksheet, areas: readonly CellRange[]): number[] {
	const rows: number[] = [];
	for (const [row, info] of sheet.rowInfo)
		if (info.hidden && areas.some(({ start, end }) => row >= start.row && row <= end.row))
			rows.push(row);
	return rows;
}
