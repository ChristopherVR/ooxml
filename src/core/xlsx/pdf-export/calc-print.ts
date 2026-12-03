import type { PixelBox } from '../layout/anchors';
import type { GridMetrics } from '../layout/metrics';
import { hasPrintContent, type PrintPage } from '../layout/print-layout';
import type { Workbook, Worksheet } from '../model';

export const CALC_PRINT_UNIT = 96 / 2540;
/** The Calc print device rounds the one-point cell inset up to a whole coordinate. */
export const CALC_CELL_PADDING = 36 * CALC_PRINT_UNIT;

/** Calc skips pages without cell content or intersecting drawing bounds. */
export function calcPrintPages(
	workbook: Workbook,
	sheet: Worksheet,
	metrics: GridMetrics,
	pages: readonly PrintPage[],
	bounds: readonly PixelBox[],
): PrintPage[] {
	const visible: PrintPage[] = [];
	for (const page of pages) {
		const { start, end } = page.range;
		const left = metrics.colLeft(start.col);
		const top = metrics.rowTop(start.row);
		const right = metrics.colLeft(end.col + 1);
		const bottom = metrics.rowTop(end.row + 1);
		const hasDrawing = bounds.some(
			(b) => b.x < right && b.y < bottom && b.x + b.w > left && b.y + b.h > top,
		);
		const hasCell = page.rows.some((row) => {
			const cells = sheet.rows.get(row);
			return (
				cells &&
				page.columns.some((col) => {
					const cell = cells.get(col);
					return cell !== undefined && hasPrintContent(workbook, cell);
				})
			);
		});
		if (hasDrawing || hasCell) visible.push({ ...page, number: visible.length + 1 });
	}
	return visible;
}
