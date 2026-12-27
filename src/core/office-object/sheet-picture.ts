import {
	createGridMetrics,
	formatRange,
	loadXlsx,
	saveXlsx,
	type CellRange,
	type GridMetrics,
	type MeasureText,
	type Workbook,
	type Worksheet,
} from '../xlsx/index';
import { cellsSvg, estimateText } from './sheet-cells-svg';
import { drawingsSvg } from './sheet-drawings-svg';
import { objectRange, rangeAfterEdit } from './sheet-range';
import { svgDocument, type OfficeObjectPicture } from './svg';

const LIMITS = { maxTotalBytes: 200 * 1024 * 1024, maxParts: 5_000, maxXmlElements: 1_500_000 };

/** The part of a sheet that one picture is of. */
export interface SheetArea {
	workbook: Workbook;
	sheet: Worksheet;
	index: number;
	range: CellRange;
	metrics: GridMetrics;
}

const read = (bytes: Uint8Array) => loadXlsx(bytes, { limits: LIMITS });

/** The cells and drawings an embedded workbook shows of its active sheet. */
export async function sheetPicture(
	bytes: Uint8Array,
	measureText: MeasureText = estimateText,
): Promise<OfficeObjectPicture> {
	const workbook = await read(bytes);
	const index = workbook.sheets[workbook.activeSheet] ? workbook.activeSheet : 0;
	const sheet = workbook.sheets[index];
	if (!sheet) return svgDocument('', { x: 0, y: 0, w: 448, h: 200 });
	const metrics = createGridMetrics(sheet, { zoom: 100 });
	const range = objectRange(workbook, sheet, metrics);
	const area: SheetArea = { workbook, sheet, index, range, metrics };
	const x = metrics.colLeft(range.start.col);
	const y = metrics.rowTop(range.start.row);
	return svgDocument(cellsSvg(area, measureText) + drawingsSvg(area), {
		x,
		y,
		w: metrics.colLeft(range.end.col) + metrics.colWidth(range.end.col) - x,
		h: metrics.rowTop(range.end.row) + metrics.rowHeight(range.end.row) - y,
	});
}

/** The workbook as edited, showing the cells that were added when it showed all of them before. */
export async function sheetAfterEdit(before: Uint8Array, after: Uint8Array): Promise<Uint8Array> {
	const [old, workbook] = await Promise.all([read(before), read(after)]);
	const range = rangeAfterEdit(old, workbook);
	if (!range) return after;
	workbook.oleSize = formatRange(range);
	return saveXlsx(workbook);
}
