import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder } from '../layout/input';
import type { LayoutCellGeometry } from '../layout/result';
import { cssRgba } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfPageBaselinePx, wordPdfPageColumnPx } from './pdf-word-baseline';

/** Word snaps a body table's solid border geometry to printer rows and columns before painting. */
export function paintPageCellBorders(
	page: PdfVectorPage,
	pageHeight: number,
	columnX: number,
	tableX: number,
	rowY: number,
	rowHeight: number,
	geometry: LayoutCellGeometry,
	lastCell: boolean,
	lastRow: boolean,
): boolean {
	const { borders, widthPx: width } = geometry;
	if (!geometry.borderInsetsReserved || !borders) return false;
	if (Object.values(borders).some((border) => border.style !== 'solid' || border.compound))
		return false;
	const pt = 0.75;
	const column = wordPdfPx(columnX);
	const pageX = (offset: number) =>
		wordPdfPageColumnPx(column + wordPdfPx(offset - columnX), page.width / pt) * pt;
	const pageY = (offset: number) => (pageHeight - wordPdfPageBaselinePx(offset, pageHeight)) * pt;
	const x = tableX + geometry.xPx;
	const top = pageY(rowY);
	const bottom = pageY(rowY + rowHeight);
	const left = pageX(x);
	const horizontal = pageX(x + width) - left;
	const native = (value: number) => Number(value.toPrecision(5));
	const rect = (
		border: LayoutBorder,
		left: number,
		bottom: number,
		width: number,
		height: number,
	) => {
		const color = cssRgba(border.color);
		if (!color || color.a === 0 || !(width > 0 && height > 0)) return;
		page.withRgbPrecision(3, () => page.fillColor(color.r, color.g, color.b));
		page.rect(native(left), native(bottom), native(width), native(height));
		page.op('f*');
	};
	const lineWidth = (border: LayoutBorder) => wordPdfBorderPx(border.widthPx);
	inWordPdfPagePoints(page, pageHeight, () => {
		if (borders.top) {
			const stroke = lineWidth(borders.top) * pt;
			rect(borders.top, left, top - stroke, horizontal, stroke);
		}
		if (borders.left) {
			const stroke = lineWidth(borders.left);
			const start = pageX(x + (borders.left.widthPx - stroke) / 2);
			rect(borders.left, start, bottom, stroke * pt, top - bottom);
		}
		if (lastCell && borders.right) {
			const stroke = lineWidth(borders.right);
			const start = pageX(x + width - (borders.right.widthPx + stroke) / 2);
			rect(borders.right, start, bottom, stroke * pt, top - bottom);
		}
		if (lastRow && borders.bottom) {
			const stroke = lineWidth(borders.bottom);
			const start = pageY(rowY + rowHeight - stroke);
			rect(borders.bottom, left, start - stroke * pt, horizontal, stroke * pt);
		}
	});
	return true;
}
