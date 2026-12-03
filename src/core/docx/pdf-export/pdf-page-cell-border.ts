import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder } from '../layout/input';
import type { LayoutCellGeometry } from '../layout/result';
import { cssRgba, wordPdfColorChannel } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfBoxOriginPx, wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

const pt = 0.75;
const native = (value: number) => Number(value.toPrecision(5));
const lineWidth = (border: LayoutBorder | undefined) => wordPdfBorderPx(border?.widthPx ?? 0);

function cellPageGrid(
	page: PdfVectorPage,
	pageHeight: number,
	columnX: number,
	tableTop: number | undefined,
) {
	const column = tableTop === undefined ? wordPdfBoxOriginPx(columnX) : wordPdfPx(columnX);
	const row = tableTop === undefined ? undefined : wordPdfBoxOriginPx(tableTop);
	return {
		x: (offset: number) =>
			wordPdfPageColumnPx(column + wordPdfPx(offset - columnX), page.width / pt) * pt,
		y: (offset: number) =>
			wordPdfPageRowPt(
				row === undefined || tableTop === undefined ? offset : row + wordPdfPx(offset - tableTop),
				pageHeight,
			),
	};
}

function pageCellRect(
	page: PdfVectorPage,
	pageHeight: number,
	colorValue: string,
	left: number,
	bottom: number,
	width: number,
	height: number,
): void {
	const color = cssRgba(colorValue);
	if (!color || color.a === 0 || !(width > 0 && height > 0)) return;
	// Word subtracts the single-precision edges in page-top coordinates.
	const boxHeight = wordPdfPx(pageHeight) * pt;
	const drawnWidth = native(Math.fround(left + width) - Math.fround(left));
	const drawnHeight = native(
		Math.fround(boxHeight - bottom) - Math.fround(boxHeight - (bottom + height)),
	);
	if (!(drawnWidth > 0 && drawnHeight > 0)) return;
	page.fillColor(
		wordPdfColorChannel(color.r),
		wordPdfColorChannel(color.g),
		wordPdfColorChannel(color.b),
	);
	page.rect(native(left), native(bottom), drawnWidth, drawnHeight);
	page.op('f*');
}

/** Word fills the interior of a table cell on the same printer grid as its rules. */
export function paintPageCellShading(
	page: PdfVectorPage,
	pageHeight: number,
	geometry: LayoutCellGeometry,
	frame: {
		columnX: number;
		tableX: number;
		tableTop?: number;
		rowY: number;
		rowHeight: number;
		firstCell: boolean;
		lastCell: boolean;
		lastRow: boolean;
	},
): boolean {
	const { borders, shading } = geometry;
	if (!geometry.borderInsetsReserved || !borders || !shading) return false;
	if (Object.values(borders).some((border) => border.style !== 'solid' || border.compound))
		return false;
	const { columnX, tableX, tableTop, rowY, rowHeight, firstCell, lastCell, lastRow } = frame;
	const { x: pageX, y: pageY } = cellPageGrid(page, pageHeight, columnX, tableTop);
	const x = tableX + geometry.xPx;
	const right = borders.right;
	const leftStroke = lineWidth(borders.left);
	const leftInset = firstCell ? 0 : ((borders.left?.widthPx ?? 0) - leftStroke) / 2;
	const rightWidth = right?.widthPx ?? 0;
	// An inline table's last fill ends at the grid edge before the outside rule's stroke inset.
	const rightInset = lastCell && tableTop === undefined ? 0 : (rightWidth - lineWidth(right)) / 2;
	const insideLeft = pageX(x + leftInset) + leftStroke * pt;
	const insideRight = pageX(x + geometry.widthPx + rightInset - (lastCell ? rightWidth : 0));
	const rowTop = tableTop === undefined ? wordPdfBoxOriginPx(rowY) : rowY;
	const top = pageY(rowTop + lineWidth(borders.top));
	const bottom = pageY(rowY + rowHeight - (lastRow ? lineWidth(borders.bottom) : 0));
	inWordPdfPagePoints(page, pageHeight, () =>
		pageCellRect(
			page,
			pageHeight,
			shading,
			insideLeft,
			bottom,
			insideRight - insideLeft,
			top - bottom,
		),
	);
	return true;
}

/** Word snaps solid table borders to printer rows and columns before painting. */
export function paintPageCellBorders(
	page: PdfVectorPage,
	pageHeight: number,
	columnX: number,
	tableX: number,
	rowY: number,
	rowHeight: number,
	geometry: LayoutCellGeometry,
	topMargin: number,
	{
		firstCell,
		lastCell,
		firstRow,
		lastRow,
		tableTop,
	}: {
		firstCell: boolean;
		lastCell: boolean;
		firstRow: boolean;
		lastRow: boolean;
		tableTop?: number;
	},
): boolean {
	const { borders, widthPx: width } = geometry;
	if (!geometry.borderInsetsReserved || !borders) return false;
	if (Object.values(borders).some((border) => border.style !== 'solid' || border.compound))
		return false;
	const { x: pageX, y: pageY } = cellPageGrid(page, pageHeight, columnX, tableTop);
	const x = tableX + geometry.xPx;
	const rowTop = tableTop === undefined ? wordPdfBoxOriginPx(rowY) : rowY;
	const top = pageY(rowTop);
	const bottom = pageY(rowY + rowHeight);
	const left = pageX(x);
	const horizontal = pageX(x + width) - left;
	const rect = (
		border: LayoutBorder,
		left: number,
		bottom: number,
		width: number,
		height: number,
	) => pageCellRect(page, pageHeight, border.color, left, bottom, width, height);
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
		const rightX = x + width + inset - (lastCell ? rail.widthPx : 0);
		const rightRail = pageX(rightX);
		const rightStroke = pageX(rightX + strokePx) - rightRail;
		const topBand = pageY(rowTop + strokePx + wordPdfPx(topMargin));
		const bottomBand = lastRow ? pageY(rowY + rowHeight - strokePx) : bottom;
		if (stroke > 0 && topBand >= bottomBand && rightRail > leftRail + stroke) {
			inWordPdfPagePoints(page, pageHeight, () => {
				const vertical = (x: number, high: number, low: number, width = stroke) =>
					rect(rail, x, low, width, high - low);
				const horizontal = (y: number) =>
					rect(rail, leftRail + stroke, y, rightRail - leftRail - stroke, stroke);
				const corner = (x: number, y: number, width = stroke) => rect(rail, x, y, width, stroke);
				const topOfLeft = firstRow && !firstCell ? top - stroke : top;
				vertical(leftRail, topOfLeft, topBand);
				if (firstRow) corner(leftRail, top - stroke);
				horizontal(top - stroke);
				if (lastCell) {
					vertical(rightRail, top, topBand, rightStroke);
					if (firstRow) corner(rightRail, top - stroke, rightStroke);
				}
				vertical(leftRail, topBand, bottomBand);
				if (lastRow) {
					corner(leftRail, bottomBand - stroke);
					if (firstCell) corner(leftRail, bottomBand - stroke);
					horizontal(bottomBand - stroke);
				}
				if (lastCell) {
					vertical(rightRail, topBand, bottomBand, rightStroke);
					if (lastRow) {
						corner(rightRail, bottomBand - stroke, rightStroke);
						corner(rightRail, bottomBand - stroke, rightStroke);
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
