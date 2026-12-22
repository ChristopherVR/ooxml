// Draws a PivotTable again after a merge. In a room the definition of a report is one value and its
// cells are many, so when two people change one report at the same moment the definition is one
// person's and the cells can be a mix of both.
//
// Nothing somebody typed may be lost, so a cell with content is only touched when the room proves
// that the drawing of a definition that lost wrote it (`collab/pivot-merges.ts`): never because it
// looks like that. What is sent is only the removal of such cells, which cannot win over anything
// written at the same moment. The value the shared definition gives is drawn in empty cells on each
// peer and not sent. What cannot be proven stays, and the report is marked as mixed.
import {
	type CellRange,
	formatAddress,
	parseAddress,
	rangeContains,
	rangesIntersect,
} from '../address';
import { deleteCell, getCell, putCell } from '../cells';
import type { CellValue, PivotTable, Workbook, Worksheet } from '../model';
import { pivotGrid, type PivotGrid } from '../pivot/aggregate';
import { isPivotFill, markPivotOutput, pivotFills, pivotOutputMixed } from '../pivot/output-marks';
import { isVolatilePivot, sameOutput } from '../pivot/output-match';
import { intersectsPivot } from '../pivot/regions';
import { pivotSourceRange } from '../pivot/source';
import type { ExternalChange } from './external';
import { pivotStyler, type PivotStyler } from './pivot-formats';

/** A definition that lost and whose cells can still be on the sheet. */
export interface FormerReport {
	pivot: PivotTable;
	/** Proven: its drawing wrote what the cell holds now. */
	drew(row: number, col: number): boolean;
	/** Not proven, but its author wrote the cell: worth a mark when it looks like the drawing. */
	suspect(row: number, col: number): boolean;
}

/** A report whose cells may not be its own after a merge. */
export interface MergedReport {
	pivot: PivotTable;
	formers: readonly FormerReport[];
	/** Cells that differ come from a conflict, whoever wrote them. */
	conflict: boolean;
	/** More definitions lost at once than are looked at. */
	more: boolean;
	/** The cell was not written by the drawing of the definition, as far as is known. */
	foreign(row: number, col: number): boolean;
}

export interface RedrawResult {
	change: ExternalChange | undefined;
	/** Addresses to remove from the room, by sheet index. */
	cleared: Map<number, string[]>;
	/** Names of reports that still show cells their definition does not give. */
	mixed: string[];
}

function layoutOf(pivot: PivotTable): { grid: PivotGrid; range: CellRange } | undefined {
	try {
		const grid = pivotGrid(pivot);
		const { start } = pivot.location;
		const end = {
			row: start.row + grid.values.length - 1,
			col: start.col + (grid.values[0]?.length ?? 0) - 1,
		};
		return { grid, range: { start, end } };
	} catch {
		return undefined; // A definition that cannot be laid out drew nothing.
	}
}

/** Whether the report lies over something else now, so drawing it could cover that. */
function covers(workbook: Workbook, index: number, sheet: Worksheet, pivot: PivotTable): boolean {
	const { location } = pivot;
	let source: ReturnType<typeof pivotSourceRange> | undefined;
	try {
		source = pivotSourceRange(workbook, index, pivot.source);
	} catch {
		// The source is gone; the report is drawn from its own records.
	}
	return (
		(source?.sheet === index && rangesIntersect(source.range, location)) ||
		sheet.merges.some((range) => rangesIntersect(range, location)) ||
		sheet.tables.some((table) => rangesIntersect(table.range, location)) ||
		intersectsPivot(sheet, location, pivot)
	);
}

/** Redraws the reports of `merged`; `moved` when definitions changed, so earlier fills are redone. */
export function redrawPivots(
	workbook: Workbook,
	change: ExternalChange | undefined,
	merged: readonly MergedReport[],
	moved: boolean,
	/** Whether the room has no value in a cell. */
	empty: (sheet: number, address: string) => boolean,
): RedrawResult {
	const cleared = new Map<number, string[]>();
	const mixed: string[] = [];
	const drawn: { sheet: number; row: number; col: number }[] = [];
	const byPivot = new Map(merged.map((entry) => [entry.pivot, entry]));
	workbook.sheets.forEach((sheet, index) => {
		const fills = pivotFills(sheet);
		const refill: { row: number; col: number }[] = [];
		if (moved)
			for (const address of [...fills.keys()]) {
				const at = parseAddress(address);
				if (
					at &&
					isPivotFill(sheet, address, getCell(sheet, at.row, at.col)) &&
					empty(index, address)
				) {
					deleteCell(sheet, at.row, at.col);
					drawn.push({ sheet: index, ...at });
					refill.push(at);
				}
				fills.delete(address);
			}
		for (const pivot of sheet.pivotTables ?? []) {
			const known = byPivot.get(pivot);
			if (!known && !refill.some((at) => rangeContains(pivot.location, at))) continue;
			if (isVolatilePivot(pivot)) continue;
			const left = redrawOne(pivot, known);
			markPivotOutput(pivot, left);
			if (left) mixed.push(pivot.name);
		}

		function redrawOne(pivot: PivotTable, known: MergedReport | undefined): boolean {
			const { location } = pivot;
			const formers = known?.formers ?? [];
			const conflict = !!known?.conflict || pivotOutputMixed(pivot);
			const layout = layoutOf(pivot);
			// The writer of a definition records the area it filled; another size is not drawn here.
			if (
				!layout ||
				layout.range.end.row !== location.end.row ||
				layout.range.end.col !== location.end.col
			)
				return conflict;
			const { grid } = layout;
			// A lost definition is only laid out when one of its cells is found.
			const layouts = new Map<FormerReport, ReturnType<typeof layoutOf>>();
			const looksLike = (former: FormerReport, row: number, col: number, value: CellValue) => {
				if (!layouts.has(former)) layouts.set(former, layoutOf(former.pivot));
				const old = layouts.get(former);
				if (!old || !rangeContains(old.range, { row, col })) return false;
				const { start } = old.range;
				return sameOutput(old.grid.values[row - start.row]?.[col - start.col], value);
			};
			const drewBy = (row: number, col: number, value: CellValue) =>
				formers.find((former) => former.drew(row, col) && looksLike(former, row, col, value));
			const stylers = new Map<FormerReport | undefined, PivotStyler>();
			const styler = (former?: FormerReport): PivotStyler => {
				let one = stylers.get(former);
				if (!one) {
					one = pivotStyler(workbook, pivot, grid, location, former?.pivot);
					stylers.set(former, one);
				}
				return one;
			};
			const clear = (row: number, col: number): void => {
				deleteCell(sheet, row, col);
				drawn.push({ sheet: index, row, col });
				const list = cleared.get(index);
				const address = formatAddress({ row, col });
				if (list) list.push(address);
				else cleared.set(index, [address]);
			};
			let left = !!known?.more;
			const draw: { row: number; col: number; value: CellValue; own: boolean }[] = [];
			grid.values.forEach((line, r) =>
				line.forEach((value, c) => {
					const row = location.start.row + r;
					const col = location.start.col + c;
					const cell = getCell(sheet, row, col);
					const shown = cell?.value ?? null;
					const formula = cell?.formula !== undefined;
					if (!formula && sameOutput(shown, value)) {
						// The same number can still have the format of the definition that lost.
						if (shown === null || !formers.length) return;
						const former = drewBy(row, col, shown);
						if (former && styler(former).place(cell?.styleId, r, c) !== cell?.styleId)
							draw.push({ row, col, value, own: true });
					} else if (!formula && shown === null) draw.push({ row, col, value, own: false });
					else if (!formula && drewBy(row, col, shown)) draw.push({ row, col, value, own: true });
					else if (conflict || known?.foreign(row, col)) left = true;
				}),
			);
			if (draw.length && covers(workbook, index, sheet, pivot)) left = true;
			else
				for (const { row, col, value, own } of draw) {
					if (own) clear(row, col);
					if (value === null) continue;
					const at = [row - location.start.row, col - location.start.col] as const;
					const styleId = styler().place(getCell(sheet, row, col)?.styleId, ...at);
					const cell = { value, ...(styleId !== undefined ? { styleId } : {}) };
					putCell(sheet, row, col, cell);
					fills.set(formatAddress({ row, col }), cell);
					if (!own) drawn.push({ sheet: index, row, col });
				}
			for (const former of formers) {
				const { start, end } = former.pivot.location;
				for (let { row } = start; row <= end.row; row++)
					for (let { col } = start; col <= end.col; col++) {
						const at = { row, col };
						if (rangeContains(location, at)) continue;
						const cell = getCell(sheet, row, col);
						if (!cell || cell.value === null || cell.formula !== undefined) continue;
						const proven = former.drew(row, col);
						if (!proven && !former.suspect(row, col)) continue;
						if (intersectsPivot(sheet, { start: at, end: at })) continue;
						if (!looksLike(former, row, col, cell.value)) continue;
						if (proven) clear(row, col);
						else left = true;
					}
			}
			return left;
		}
	});
	if (!drawn.length) return { change, cleared, mixed };
	const cells = [...(change?.cells ?? []), ...drawn];
	const sheets = [...new Set([...(change?.sheets ?? []), ...drawn.map(({ sheet }) => sheet)])];
	const next: ExternalChange = { label: 'Remote change', ...change, cells, sheets };
	delete next.ranges;
	delete next.sheet;
	if (sheets.length === 1 && sheets[0] !== undefined) next.sheet = sheets[0];
	// Without the ranges of the change itself, the views repaint the whole sheet.
	if (!next.structural && cells.length <= 1024 && (!change || change.ranges))
		next.ranges = [
			...(change?.ranges ?? []),
			...drawn.map(({ row, col }) => ({ start: { row, col }, end: { row, col } })),
		];
	return { change: next, cleared, mixed };
}
