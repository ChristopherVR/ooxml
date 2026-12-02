import { MAX_COL, MAX_ROW } from '../address';
import type { ColumnInfo, Worksheet } from '../model';
import { AxisMetrics } from './axis-metrics';
import {
	DEFAULT_MAX_DIGIT_WIDTH,
	columnWidthToPixels,
	defaultColumnPixels,
	pointsToPixels,
} from './units';

/** Pixel geometry of a sheet's grid at a zoom level (cell area only, no headers). */
export interface GridMetrics {
	colLeft(c: number): number;
	colWidth(c: number): number;
	rowTop(r: number): number;
	rowHeight(r: number): number;
	/** The visible column under `x` (hidden columns are skipped). */
	colAt(x: number): number;
	/** The visible row under `y` (hidden rows are skipped). */
	rowAt(y: number): number;
	/** Width of columns `0..maxCol` (default: the scroll extent). */
	totalWidth(maxCol?: number): number;
	/** Height of rows `0..maxRow` (default: the scroll extent). */
	totalHeight(maxRow?: number): number;
	/** Zoom in percent (100 = actual size). */
	zoom: number;
	/** Last row / column of the suggested scroll extent (used range plus the extra margin). */
	lastRow: number;
	lastCol: number;
	isRowHidden(r: number): boolean;
	isColHidden(c: number): boolean;
}

export interface GridMetricsOptions {
	/**
	 * Zoom in percent (defaults to `sheet.view.zoom`). Values of 4 or less are read as factors
	 * (`1.5` = 150%), since Excel's smallest zoom is 10%.
	 */
	zoom?: number;
	/** Maximum digit width of the workbook's default font, in pixels. */
	mdw?: number;
	/** Rows beyond the used range included in the scroll extent (default 50). */
	extraRows?: number;
	/** Columns beyond the used range included in the scroll extent (default 20). */
	extraCols?: number;
}

/** Normalizes a zoom given as percent or factor to percent within Excel's 10%-400% range. */
export function zoomPercent(zoom: number | undefined): number {
	if (zoom === undefined || !Number.isFinite(zoom) || zoom <= 0) return 100;
	const percent = zoom <= 4 ? zoom * 100 : zoom;
	return Math.min(400, Math.max(10, percent));
}

const columnPx = (info: ColumnInfo, mdw: number, defaultPx: number): number =>
	info.hidden ? 0 : info.width !== undefined ? columnWidthToPixels(info.width, mdw) : defaultPx;

/** Scales pixel sizes by a zoom (percent) to whole pixels; a visible line stays at least 1 px. */
function pixelScale(zoom: number): (px: number) => number {
	const factor = zoom / 100;
	return (px) => (px > 0 ? Math.max(1, Math.round(px * factor)) : 0);
}

/** The column widths (default, custom and hidden) as an axis, scaled by `scale`. */
function columnAxis(sheet: Worksheet, mdw: number, scale: (px: number) => number): AxisMetrics {
	const defaultColPx = defaultColumnPixels(sheet.defaultColWidth, mdw);
	const cols = [...sheet.columns];
	// A trailing uniform column range up to MAX_COL (e.g. min=0, max=16383) becomes the axis
	// default instead of expanding into 16,384 individual override entries.
	let tailIndex = -1;
	let tailMin = 0;
	let tailPx = defaultColPx;
	for (let i = cols.length - 1; i >= 0; i--) {
		const info = cols[i]!;
		if (info.max >= MAX_COL) {
			const min = Math.max(0, info.min);
			if (min <= MAX_COL >> 1) {
				tailIndex = i;
				tailMin = min;
				tailPx = columnPx(info, mdw, defaultColPx);
			}
			break;
		}
	}
	const axisDefaultPx = tailIndex >= 0 ? tailPx : defaultColPx;
	const overrides = new Map<number, number>();
	if (tailIndex >= 0 && defaultColPx !== axisDefaultPx) {
		for (let c = 0; c < tailMin; c++) overrides.set(c, defaultColPx);
	}
	for (let i = 0; i < cols.length; i++) {
		if (i === tailIndex) continue;
		const info = cols[i]!;
		const px = columnPx(info, mdw, defaultColPx);
		const last = Math.min(info.max, i < tailIndex ? tailMin - 1 : MAX_COL);
		const first = Math.max(0, info.min);
		if (first > last) continue;
		if (px === axisDefaultPx) {
			for (let c = first; c <= last; c++) overrides.delete(c);
		} else {
			for (let c = first; c <= last; c++) overrides.set(c, px);
		}
	}
	const scaledDefault = scale(axisDefaultPx);
	const colOverrides: [number, number][] = [];
	for (const [c, px] of overrides) {
		const scaled = scale(px);
		if (scaled !== scaledDefault) colOverrides.push([c, scaled]);
	}
	return new AxisMetrics(scaledDefault, MAX_COL + 1, colOverrides);
}

/**
 * The column widths of `createGridMetrics(sheet, options).colWidth`, read from the column
 * definitions alone: unlike the full metrics, this never walks the sheet's cells or rows.
 */
export function createColumnWidths(
	sheet: Worksheet,
	options: Pick<GridMetricsOptions, 'zoom' | 'mdw'> = {},
): (c: number) => number {
	const zoom = zoomPercent(options.zoom ?? sheet.view.zoom);
	const cols = columnAxis(sheet, options.mdw ?? DEFAULT_MAX_DIGIT_WIDTH, pixelScale(zoom));
	return (c) => cols.size(c);
}

/** Builds the grid geometry of a sheet. Sizes are whole pixels scaled by the zoom. */
export function createGridMetrics(sheet: Worksheet, options: GridMetricsOptions = {}): GridMetrics {
	return gridMetrics(sheet, options);
}

/** Print dimensions expressed in the same coordinate system as the drawing anchors. */
export function createPrintGridMetrics(
	sheet: Worksheet,
	digits: { screen: number; print: number },
	defaultRowHeight: number,
): GridMetrics {
	return gridMetrics(
		sheet,
		{ zoom: 100, mdw: digits.screen },
		{ columnScale: digits.print / digits.screen, defaultRowHeight },
	);
}

function gridMetrics(
	sheet: Worksheet,
	options: GridMetricsOptions,
	print?: { columnScale: number; defaultRowHeight: number },
): GridMetrics {
	const zoom = zoomPercent(options.zoom ?? sheet.view.zoom);
	const mdw = options.mdw ?? DEFAULT_MAX_DIGIT_WIDTH;
	const scale = pixelScale(zoom);
	const cols = columnAxis(sheet, mdw, print ? (px) => px * print.columnScale : scale);

	const rowPx = print
		? (pt: number) => (pt > 0 ? pt * (96 / 72) : 0)
		: (pt: number) => scale(pointsToPixels(pt));
	const defaultRowPx = rowPx(print?.defaultRowHeight ?? sheet.defaultRowHeight);
	const rowOverrides: [number, number][] = [];
	for (const [r, info] of sheet.rowInfo) {
		if (info.hidden) rowOverrides.push([r, 0]);
		else if (info.height !== undefined) rowOverrides.push([r, rowPx(info.height)]);
	}
	const rows = new AxisMetrics(defaultRowPx, MAX_ROW + 1, rowOverrides);

	let lastRowUsed = 0;
	let lastColUsed = 0;
	for (const [row, cells] of sheet.rows) {
		if (cells.size === 0) continue;
		if (row > lastRowUsed) lastRowUsed = row;
		for (const col of cells.keys()) if (col > lastColUsed) lastColUsed = col;
	}
	for (const r of sheet.rowInfo.keys()) if (r > lastRowUsed) lastRowUsed = r;
	for (const merge of sheet.merges) {
		if (merge.end.row > lastRowUsed) lastRowUsed = merge.end.row;
		if (merge.end.col > lastColUsed) lastColUsed = merge.end.col;
	}
	for (const info of sheet.columns)
		if (info.max < MAX_COL && info.max > lastColUsed) lastColUsed = info.max;
	const lastRow = Math.min(MAX_ROW, lastRowUsed + (options.extraRows ?? 50));
	const lastCol = Math.min(MAX_COL, lastColUsed + (options.extraCols ?? 20));

	return {
		zoom,
		lastRow,
		lastCol,
		colLeft: (c) => cols.start(c),
		colWidth: (c) => cols.size(c),
		rowTop: (r) => rows.start(r),
		rowHeight: (r) => rows.size(r),
		colAt: (x) => cols.at(x),
		rowAt: (y) => rows.at(y),
		totalWidth: (maxCol = lastCol) => cols.start(Math.min(maxCol, MAX_COL) + 1),
		totalHeight: (maxRow = lastRow) => rows.start(Math.min(maxRow, MAX_ROW) + 1),
		isRowHidden: (r) => rows.size(r) === 0,
		isColHidden: (c) => cols.size(c) === 0,
	};
}
