import {
	formatAddress,
	parseAddress,
	parseRange,
	rangeContains,
	type CellAddress,
	type CellRange,
} from '../xlsx/address';
import { forEachCellInRange, getCell } from '../xlsx/cells';
import { cellRange } from '../xlsx/edit/range-math';
import { isSpilledCell } from '../xlsx/formula/spill';
import { isCellError, type Cell, type Workbook, type Worksheet } from '../xlsx/model';
import { follow, shiftOf, type NamedCells } from './xlsx-edit-places';
import { isFilled, reviewed, type XlsxEditStep } from './xlsx-edit-step';
import type { XlsxEdit } from './xlsx-edits';

/**
 * What the cells an edit writes hold in the end. A table fills and renames its headers, and an
 * array formula refills its range, so it is not always what was typed.
 */

/** The cells one edit types into or empties, followed one by one. */
interface Watched {
	sheet: number;
	cells: { address: string; input: string; at: CellRange }[];
}

/** The cells to look at again after `edit`, before it runs. */
export function watchedBy(edit: XlsxEdit, workbook: Workbook): Watched | undefined {
	if (edit.op === 'setCells' && Array.isArray(edit.cells)) {
		// Typed twice in one edit, a cell keeps the last input.
		const cells = new Map<string, Watched['cells'][number]>();
		for (const { address, input } of edit.cells) {
			const at = parseAddress(String(address));
			if (at)
				cells.set(formatAddress(at), {
					address: formatAddress(at),
					input,
					at: cellRange(at.row, at.col),
				});
		}
		return { sheet: edit.sheet, cells: [...cells.values()] };
	}
	if (edit.op !== 'clear' || !['all', 'contents'].includes(edit.what ?? 'contents'))
		return undefined;
	const sheet = workbook.sheets[edit.sheet];
	const range = parseRange(String(edit.range));
	if (!sheet || !range) return undefined;
	const cells: Watched['cells'] = [];
	forEachCellInRange(sheet, range, (cell, row, col) => {
		if (isFilled(cell) && (isSpilledCell(cell) || headerOf(sheet, row, col) !== undefined))
			cells.push({ address: formatAddress({ row, col }), input: '', at: cellRange(row, col) });
	});
	return { sheet: edit.sheet, cells };
}

/** Moves watched cells the way `edit` moves them, forgetting those it deletes. */
export function followWatched(
	watched: Watched | undefined,
	edit: XlsxEdit,
	workbook: Workbook,
): Watched | undefined {
	if (!watched || !(shiftOf(edit) || edit.op === 'addSheet' || edit.op === 'deleteSheet'))
		return watched;
	let sheet = watched.sheet;
	const cells = watched.cells.flatMap((cell) => {
		const next = follow({ sheet: watched.sheet, ranges: [cell.at] }, edit, workbook);
		if (!next?.ranges[0]) return [];
		sheet = next.sheet;
		return [{ ...cell, at: next.ranges[0] }];
	});
	return { sheet, cells };
}

/** The name a table saves in this header cell, whatever the cell holds. */
function headerOf(sheet: Worksheet, row: number, col: number): string | undefined {
	const table = sheet.tables.find(
		(item) =>
			item.headerRow && item.range.start.row === row && rangeContains(item.range, { row, col }),
	);
	return table?.columns[col - table.range.start.col]?.name;
}

/** Whether a cell holds what was typed, as Excel reads it: a number or date is not compared. */
function asTyped(cell: Cell | undefined, input: string): boolean {
	const typed = input.trim().replace(/^'/u, '');
	if (!cell || !isFilled(cell)) return typed === '';
	if (typed === '') return false;
	if (cell.formula !== undefined) return true;
	const value = isCellError(cell.value) ? cell.value.error : cell.value;
	return typeof value !== 'string' || value.trim() === typed;
}

const contains = (area: NamedCells, sheet: number, at: CellAddress) =>
	area.sheet === sheet && area.ranges.some((range) => rangeContains(range, at));

/** Fills `results` and `covered` of each step from the workbook with every edit applied. */
export function settleSteps(
	after: Workbook,
	steps: readonly XlsxEditStep[],
	watched: readonly (Watched | undefined)[],
	named: readonly (NamedCells | undefined)[],
	maxLost: number,
): void {
	// From the last edit back: a cell a later edit writes or empties is that edit's to report.
	const typed = new Set<string>();
	const emptied: NamedCells[] = [];
	for (let index = steps.length - 1; index >= 0; index--) {
		const step = steps[index]!;
		const item = watched[index];
		const sheet = item && after.sheets[item.sheet];
		if (item && sheet)
			for (const { address, input, at } of item.cells) {
				const { row, col } = at.start;
				const key = `${item.sheet}:${row}:${col}`;
				if (typed.has(key) || emptied.some((area) => contains(area, item.sheet, at.start)))
					continue;
				const cell = getCell(sheet, row, col);
				const header = isFilled(cell ?? { value: null }) ? undefined : headerOf(sheet, row, col);
				if (header !== undefined ? input.trim() !== header : !asTyped(cell, input)) {
					step.resultCount++;
					if (step.results.length < maxLost)
						step.results.push({
							...(header === undefined
								? reviewed(after, cell, row, col)
								: { value: header, text: header }),
							address,
						});
				}
				const merge = sheet.merges.find((range) => rangeContains(range, at.start));
				if (input && merge && (merge.start.row !== row || merge.start.col !== col))
					step.covered.push(address);
			}
		if (item && named[index]?.says === 'typed')
			for (const { at } of item.cells) typed.add(`${item.sheet}:${at.start.row}:${at.start.col}`);
		if (named[index]?.says === 'emptied') emptied.push(named[index]!);
		// What a cleared cell still holds is not lost.
		if (step.lostCount && step.resultCount && !step.cells) {
			const kept = new Set(step.results.map((cell) => cell.address));
			step.lost = step.lost.filter((cell) => !kept.has(cell.address));
			step.lostCount -= step.resultCount;
		}
	}
}
