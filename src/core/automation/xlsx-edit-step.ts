import {
	formatAddress,
	formatRange,
	parseAddress,
	rangeContains,
	type CellRange,
} from '../xlsx/address';
import { embeddedPicture, forEachCellInRange, getCell } from '../xlsx/cells';
import { displayText } from '../xlsx/display-text';
import { forEachChart } from '../xlsx/drawing-charts';
import {
	isCellError,
	type Cell,
	type CellValue,
	type DrawingAnchor,
	type Workbook,
	type Worksheet,
} from '../xlsx/model';
import { atRisk } from './xlsx-edit-places';
import type { XlsxEdit } from './xlsx-edits';

/** What one workbook edit meets and what goes with it, looked at just before and after it runs. */

/** A cell as it was before an edit: its value, formula (without `=`) and displayed text. */
export interface XlsxReviewedCell {
	address: string;
	value: CellValue;
	formula?: string;
	text: string;
	/** The cell shows a picture (Place in Cell); its value is then an error only Excel's file needs. */
	picture?: true;
}

/** What one edit of a batch meets, in the workbook as the edits before it left it. */
export interface XlsxEditStep {
	/** The sheet's name before the edit (the new sheet's for `addSheet`), if it has one. */
	sheet?: string;
	/** For `setCells`: what each cell held, in the order of the edit. */
	cells?: XlsxReviewedCell[];
	/** Filled cells the edit removes (hidden ones too), at most `XlsxEditReviewOptions.maxLost`. */
	lost: XlsxReviewedCell[];
	lostCount: number;
	/** What else goes with the edit: comments and notes, and tables by name. */
	lostComments: number;
	/** Pictures, charts and shapes that go, or that lose the cells under them and shrink to nothing. */
	lostDrawings: number;
	lostTables: string[];
	/** Defined names the edit leaves pointing at nothing (`#REF!`); a sheet's own as `Sheet!Name`. */
	brokenNames: string[];
	/** Chart series the edit leaves without some of their cells' references (`#REF!`). */
	brokenSeries: number;
	/** Merged cells that clearing formats splits. */
	splitMerges: number;
	/**
	 * Cells the edit types into or clears that end up holding something else once every edit has
	 * run: a table keeps its headers filled and different, and an array formula fills its range
	 * again. `address` is the edit's own; at most `maxLost` of `resultCount`.
	 */
	results: XlsxReviewedCell[];
	resultCount: number;
	/** Cells typed into that a merged cell covers, so what they hold does not show. */
	covered: string[];
	/** For `setName`: the formula the name had. */
	previousFormula?: string;
	/** Where the edited cells are once every edit is applied; absent when nothing is left of them. */
	at?: { sheet: number; ranges: string[] };
}

/** A cell as a review shows it. */
export function reviewed(
	workbook: Workbook,
	cell: Cell | undefined,
	row: number,
	col: number,
): XlsxReviewedCell {
	const picture =
		cell && (embeddedPicture(workbook, cell) || (isCellError(cell.value) && cell.value.picture));
	return {
		address: formatAddress({ row, col }),
		value: cell?.value ?? null,
		...(cell?.formula !== undefined && { formula: cell.formula }),
		text: cell && !picture ? displayText(workbook, cell) : '',
		...(picture && { picture: true as const }),
	};
}

export const isFilled = (cell: Cell) =>
	cell.formula !== undefined || (cell.value !== null && cell.value !== '');

function filledCells(workbook: Workbook, sheet: Worksheet, range: CellRange): XlsxReviewedCell[] {
	const found: { row: number; col: number; cell: Cell }[] = [];
	forEachCellInRange(sheet, range, (cell, row, col) => {
		if (isFilled(cell)) found.push({ row, col, cell });
	});
	return found
		.sort((a, b) => a.row - b.row || a.col - b.col)
		.map(({ row, col, cell }) => reviewed(workbook, cell, row, col));
}

/** The defined names at `#REF!`: the same name may exist for the workbook and for a sheet. */
const brokenNames = (workbook: Workbook) =>
	workbook.definedNames
		.filter((name) => name.formula.includes('#REF!'))
		.map(({ name, localSheet }) =>
			localSheet === undefined ? name : `${workbook.sheets[localSheet]?.name ?? ''}!${name}`,
		);

function brokenSeries(workbook: Workbook): number {
	let broken = 0;
	for (const sheet of workbook.sheets)
		forEachChart(sheet.drawings, (chart) => {
			for (const { nameRef, categoriesRef, valuesRef, bubbleSizesRef } of chart.series)
				if ([nameRef, categoriesRef, valuesRef, bubbleSizesRef].some((r) => r?.includes('#REF!')))
					broken++;
		});
	return broken;
}

/** Whether nothing is left between a drawing's corners; one with a size of its own keeps it. */
function isCollapsed({ from, to }: DrawingAnchor): boolean {
	if (!to) return false;
	const none = (axis: 'row' | 'col', offset: 'rowOffset' | 'colOffset') =>
		to[axis] < from[axis] || (to[axis] === from[axis] && to[offset] <= from[offset]);
	return none('row', 'rowOffset') || none('col', 'colOffset');
}
const visibleDrawings = (sheet: Worksheet | undefined) =>
	(sheet?.drawings ?? []).filter((drawing) => !isCollapsed(drawing.anchor)).length;

/** Runs one edit and notes what it met and what went with it. */
export function takeStep(
	workbook: Workbook,
	edit: XlsxEdit,
	apply: () => void,
	maxLost: number,
): XlsxEditStep {
	const index = 'sheet' in edit ? edit.sheet : undefined;
	const sheet = index === undefined ? undefined : workbook.sheets[index];
	const name = sheet?.name;
	const range = atRisk(edit);
	const filled = sheet && range ? filledCells(workbook, sheet, range) : [];
	const cells =
		edit.op === 'setCells' && sheet && Array.isArray(edit.cells)
			? edit.cells.map((cell) => {
					const at = parseAddress(String(cell?.address));
					return at
						? reviewed(workbook, getCell(sheet, at.row, at.col), at.row, at.col)
						: { address: String(cell?.address), value: null, text: '' };
				})
			: undefined;
	const had = {
		comments: sheet?.comments.length ?? 0,
		drawings: visibleDrawings(sheet),
		tables: sheet?.tables.map((table) => table.displayName) ?? [],
		merges: sheet?.merges.length ?? 0,
		series: brokenSeries(workbook),
		names: new Set(brokenNames(workbook)),
	};
	const defined =
		edit.op === 'setName'
			? workbook.definedNames.find(
					(item) =>
						item.name.toLowerCase() === String(edit.name).toLowerCase() &&
						item.localSheet === edit.sheet,
				)?.formula
			: undefined;
	apply();
	const left = edit.op === 'deleteSheet' ? undefined : sheet;
	// Merging keeps one value, which may move to the corner.
	const lost = edit.op === 'merge' && sheet && range ? discarded(sheet, filled) : filled;
	const shown = edit.op === 'addSheet' ? workbook.sheets[workbook.activeSheet]?.name : name;
	return {
		...(shown !== undefined && { sheet: shown }),
		...(cells && { cells }),
		lost: lost.slice(0, maxLost),
		lostCount: lost.length,
		lostComments: Math.max(0, had.comments - (left?.comments.length ?? 0)),
		lostDrawings: Math.max(0, had.drawings - visibleDrawings(left)),
		lostTables: had.tables.filter(
			(table) => !left?.tables.some((item) => item.displayName === table),
		),
		brokenNames: brokenNames(workbook).filter((item) => !had.names.has(item)),
		brokenSeries: Math.max(0, brokenSeries(workbook) - had.series),
		splitMerges: edit.op === 'clear' ? Math.max(0, had.merges - (left?.merges.length ?? 0)) : 0,
		results: [],
		resultCount: 0,
		covered: [],
		...(defined !== undefined && { previousFormula: defined }),
	};
}

/** Of the cells filled before a merge, those whose value no merged corner holds now. */
function discarded(sheet: Worksheet, filled: XlsxReviewedCell[]): XlsxReviewedCell[] {
	const kept = new Set<string>();
	return filled.filter((cell) => {
		const at = parseAddress(cell.address)!;
		const merge = sheet.merges.find((range) => rangeContains(range, at));
		if (!merge) return false;
		// Row by row, the first filled cell of each merge survives in its corner.
		const corner = formatRange(merge);
		if (kept.has(corner)) return true;
		kept.add(corner);
		return false;
	});
}
