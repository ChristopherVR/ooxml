import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder } from '../layout/input';
import type { LayoutCellGeometry } from '../layout/result';
import { cssRgba } from './pdf-css-color';
import { floorWordPdfPx, inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import { wordPdfPageBaselinePx, wordPdfPageColumnPx } from './pdf-word-baseline';

/** Word snaps page-level table borders to printer rows and columns before painting. */
export function paintPageCellBorders(
	page: PdfVectorPage,
	pageHeight: number,
	columnX: number,
	tableX: number,
	rowY: number,
	rowHeight: number,
	geometry: LayoutCellGeometry,
	{
		firstCell,
		lastCell,
		firstRow,
		lastRow,
		positionedByOffset,
	}: {
		firstCell: boolean;
		lastCell: boolean;
		firstRow: boolean;
		lastRow: boolean;
		positionedByOffset: boolean;
	},
): boolean {
	const { borders, widthPx: width } = geometry;
	if (!geometry.borderInsetsReserved || !borders) return false;
	if (Object.values(borders).some((border) => border.style !== 'solid' || border.compound))
		return false;
	const pt = 0.75;
	// Word floors the left edge of an offset-positioned table, then rounds local grid edges.
	const gridX = positionedByOffset ? tableX : columnX;
	const gridColumn = positionedByOffset ? floorWordPdfPx(gridX) : wordPdfPx(gridX);
	const pageX = (x: number) =>
		wordPdfPageColumnPx(gridColumn + wordPdfPx(x - gridX), page.width / pt) * pt;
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
	const lineWidth = (border: LayoutBorder) => floorWordPdfPx(border.widthPx);
	const rail = borders.left;
	if (
		rail &&
		[borders.top, borders.right, borders.bottom].every(
			(border) => border?.color === rail.color && border.widthPx === rail.widthPx,
		)
	) {
		const strokePx = lineWidth(rail);
		const stroke = strokePx * pt;
		const inset = (rail.widthPx - strokePx) / 2;
		const leftRail = firstCell ? left : pageX(x + inset);
		const rightRail = pageX(x + width + inset - (lastCell ? rail.widthPx : 0));
		const topBand = pageY(wordPdfPx(rowY) + strokePx + wordPdfPx(geometry.borderTopMarginPx ?? 0));
		const bottomBand = lastRow ? pageY(rowY + rowHeight - strokePx) : bottom;
		if (stroke > 0 && topBand >= bottomBand && rightRail > leftRail + stroke) {
			inWordPdfPagePoints(page, pageHeight, () => {
				const vertical = (x: number, high: number, low: number) =>
					rect(rail, x, low, stroke, high - low);
				const horizontal = (y: number) =>
					rect(rail, leftRail + stroke, y, rightRail - leftRail - stroke, stroke);
				const corner = (x: number, y: number) => rect(rail, x, y, stroke, stroke);
				const topOfLeft = firstRow && !firstCell ? top - stroke : top;
				vertical(leftRail, topOfLeft, topBand);
				if (firstRow) corner(leftRail, top - stroke);
				horizontal(top - stroke);
				if (lastCell) {
					vertical(rightRail, top, topBand);
					if (firstRow) corner(rightRail, top - stroke);
				}
				vertical(leftRail, topBand, bottomBand);
				if (lastRow) {
					corner(leftRail, bottomBand - stroke);
					if (firstCell) corner(leftRail, bottomBand - stroke);
					horizontal(bottomBand - stroke);
				}
				if (lastCell) {
					vertical(rightRail, topBand, bottomBand);
					if (lastRow) {
						corner(rightRail, bottomBand - stroke);
						corner(rightRail, bottomBand - stroke);
					}
				}
			});
			return true;
		}
	}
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
