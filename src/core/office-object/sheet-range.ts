import {
	anchorToPixelBox,
	createGridMetrics,
	parseRange,
	type CellRange,
	type GridMetrics,
	type Workbook,
	type Worksheet,
} from '../xlsx/index';

/** The most a picture of a sheet shows, in pixels; Excel's own objects stop near a page too. */
const MAX_WIDTH_PX = 1600;
const MAX_HEIGHT_PX = 1600;
/** An empty sheet shows what Excel gives a new worksheet object: seven columns and ten rows. */
export const NEW_SHEET_RANGE = 'A1:G10';

const holds = (outer: CellRange, inner: CellRange) =>
	outer.start.row <= inner.start.row &&
	outer.start.col <= inner.start.col &&
	outer.end.row >= inner.end.row &&
	outer.end.col >= inner.end.col;

const around = (a: CellRange, b: CellRange): CellRange => ({
	start: { row: Math.min(a.start.row, b.start.row), col: Math.min(a.start.col, b.start.col) },
	end: { row: Math.max(a.end.row, b.end.row), col: Math.max(a.end.col, b.end.col) },
});

/** The cells with content and the cells under the drawings; `undefined` for an empty sheet. */
export function usedRange(sheet: Worksheet, metrics: GridMetrics): CellRange | undefined {
	let used: CellRange | undefined;
	const add = (range: CellRange) => (used = used ? around(used, range) : range);
	for (const [row, cells] of sheet.rows)
		for (const [col, cell] of cells)
			if (cell.value !== null || cell.formula !== undefined)
				add({ start: { row, col }, end: { row, col } });
	for (const drawing of sheet.drawings) {
		const box = anchorToPixelBox(sheet, drawing.anchor, metrics);
		add({
			start: { row: metrics.rowAt(box.y), col: metrics.colAt(box.x) },
			end: {
				row: metrics.rowAt(box.y + Math.max(0, box.h - 1)),
				col: metrics.colAt(box.x + Math.max(0, box.w - 1)),
			},
		});
	}
	return used;
}

/** `range` without the last rows and columns that do not fit in a picture. */
function fitted({ start, end }: CellRange, metrics: GridMetrics): CellRange {
	const right = metrics.colAt(metrics.colLeft(start.col) + MAX_WIDTH_PX);
	const bottom = metrics.rowAt(metrics.rowTop(start.row) + MAX_HEIGHT_PX);
	return {
		start,
		end: {
			row: Math.max(start.row, Math.min(end.row, bottom)),
			col: Math.max(start.col, Math.min(end.col, right)),
		},
	};
}

/**
 * The cells an embedded workbook shows: the range it names for this (`oleSize`), else everything
 * that is on the sheet.
 */
export function objectRange(
	workbook: Workbook,
	sheet: Worksheet,
	metrics: GridMetrics = createGridMetrics(sheet, { zoom: 100 }),
): CellRange {
	const named = workbook.oleSize ? parseRange(workbook.oleSize.replaceAll('$', '')) : undefined;
	const range = named ?? usedRange(sheet, metrics) ?? parseRange(NEW_SHEET_RANGE)!;
	return fitted(range, metrics);
}

/**
 * The range to show after an edit: a worksheet object that showed all its cells still does, so it
 * grows with them. One that showed a part of the sheet, such as its chart, keeps showing that part.
 */
export function rangeAfterEdit(before: Workbook, after: Workbook): CellRange | undefined {
	const old = before.sheets[before.activeSheet];
	const sheet = after.sheets[after.activeSheet];
	if (!before.oleSize || !old || !sheet) return undefined;
	const oldMetrics = createGridMetrics(old, { zoom: 100 });
	const oldUsed = usedRange(old, oldMetrics);
	const shown = objectRange(before, old, oldMetrics);
	if (oldUsed && !holds(shown, oldUsed)) return undefined;
	const metrics = createGridMetrics(sheet, { zoom: 100 });
	const used = usedRange(sheet, metrics);
	if (!used || holds(shown, used)) return undefined;
	return fitted(around(shown, used), metrics);
}
