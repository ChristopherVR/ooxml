import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder, LayoutTableFloating } from '../layout/input';
import type { LayoutCellGeometry } from '../layout/result';
import { cssRgba } from './pdf-css-color';
import { floorWordPdfPx, inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import { wordPdfColumnRows, wordPdfPageBaselinePx, wordPdfPageColumnPx } from './pdf-word-baseline';

const pt = 0.75;
const wordPoint = (value: number) => Number(value.toPrecision(5));
const bottomUp = (offsetPx: number, pageHeightPx: number) =>
	(pageHeightPx - wordPdfPageBaselinePx(offsetPx, pageHeightPx)) * pt;

/** Word writes cell fill on the page grid, between the cell's borders. */
export function paintPageCellShading(
	page: PdfVectorPage,
	pageHeight: number,
	x: number,
	y: number,
	height: number,
	geometry: LayoutCellGeometry,
	lastCell: boolean,
	rowBottomBorder: number,
): boolean {
	const { borders, widthPx } = geometry;
	if (!geometry.borderInsetsReserved) return false;
	if (
		borders &&
		Object.values(borders).some((border) => border.style !== 'solid' || border.compound)
	)
		return false;
	// Filled areas resolve half-column ties up, as they do for their vertical coordinates.
	const pageX = (offset: number) => wordPdfPageColumnPx(wordPdfPx(offset), page.width / pt) * pt;
	const leftBorder = borders?.left?.widthPx ?? 0;
	const left = pageX(x + leftBorder * (geometry.halfShadingLeftBorder ? 0.5 : 1));
	const right = pageX(x + widthPx - (lastCell ? (borders?.right?.widthPx ?? 0) : 0));
	const top = bottomUp(y + (borders?.top?.widthPx ?? 0), pageHeight);
	const bottom = bottomUp(y + height - rowBottomBorder, pageHeight);
	if (right > left && top > bottom)
		inWordPdfPagePoints(page, pageHeight, () => {
			page.rect(
				wordPoint(left),
				wordPoint(bottom),
				wordPoint(right - left),
				wordPoint(top - bottom),
			);
			page.op('f*');
		});
	return true;
}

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
		centeringAnchor,
		previousRightCell,
	}: {
		firstCell: boolean;
		lastCell: boolean;
		firstRow: boolean;
		lastRow: boolean;
		positionedByOffset: boolean;
		centeringAnchor: LayoutTableFloating['relativeFromH'] | undefined;
		previousRightCell: LayoutCellGeometry | undefined;
	},
): boolean {
	const { borders, widthPx: width } = geometry;
	if (!geometry.borderInsetsReserved || !borders) return false;
	if (Object.values(borders).some((border) => border.style !== 'solid' || border.compound))
		return false;
	// Floating offsets and centered frames round their origin separately from the cell grid.
	const gridX = positionedByOffset || centeringAnchor ? tableX : columnX;
	const gridColumn = positionedByOffset
		? floorWordPdfPx(gridX)
		: centeringAnchor && centeringAnchor !== 'column'
			? (wordPdfColumnRows(gridX) * 96) / 600
			: wordPdfPx(gridX);
	const pageX = (x: number) =>
		wordPdfPageColumnPx(gridColumn + wordPdfPx(x - gridX), page.width / pt) * pt;
	const pageY = (offset: number) => bottomUp(offset, pageHeight);
	const x = tableX + geometry.xPx;
	const top = pageY(rowY);
	const bottom = pageY(rowY + rowHeight);
	const left = pageX(x);
	const horizontal = pageX(x + width) - left;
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
		page.rect(wordPoint(left), wordPoint(bottom), wordPoint(width), wordPoint(height));
		page.op('f*');
	};
	const lineWidth = (border: LayoutBorder) => floorWordPdfPx(border.widthPx);
	const rail = borders.left;
	const sameStroke = (border: LayoutBorder | undefined) =>
		border?.style === 'solid' &&
		!border.compound &&
		border.color === rail?.color &&
		border.widthPx === rail.widthPx;
	if (
		rail &&
		sameStroke(borders.top) &&
		sameStroke(borders.right) &&
		(borders.bottom ? sameStroke(borders.bottom) : firstCell && lastCell)
	) {
		const strokePx = lineWidth(rail);
		const stroke = strokePx * pt;
		const inset = (rail.widthPx - strokePx) / 2;
		const leftRail = firstCell ? left : pageX(x + inset);
		const rightRail = pageX(x + width + inset - (lastCell ? rail.widthPx : 0));
		const topBand = pageY(wordPdfPx(rowY) + strokePx + wordPdfPx(geometry.borderTopMarginPx ?? 0));
		const hasBottomEdge = lastRow && borders.bottom;
		const bottomBand = hasBottomEdge ? pageY(rowY + rowHeight - strokePx) : bottom;
		const bottomStroke = bottomBand - bottom;
		const previousRail =
			previousRightCell && sameStroke(previousRightCell.borders?.right)
				? pageX(tableX + previousRightCell.xPx + previousRightCell.widthPx + inset - rail.widthPx)
				: rightRail;
		const startsRightRail = firstRow || previousRail < rightRail;
		if (stroke > 0 && topBand >= bottomBand && rightRail > leftRail + stroke) {
			inWordPdfPagePoints(page, pageHeight, () => {
				const vertical = (x: number, high: number, low: number) =>
					rect(rail, x, low, stroke, high - low);
				const horizontal = (y: number, from = leftRail + stroke, to = rightRail) =>
					rect(rail, from, y, to - from, stroke);
				const corner = (x: number, y: number, height = stroke) => rect(rail, x, y, stroke, height);
				const topOfLeft = firstRow && !firstCell ? top - stroke : top;
				vertical(leftRail, topOfLeft, topBand);
				if (firstRow) corner(leftRail, top - stroke);
				// The previous row's right edge terminates in this top rule when the row widens.
				const topRule = top - stroke;
				if (previousRail > leftRail + stroke && previousRail + 2 * stroke <= rightRail) {
					horizontal(topRule, leftRail + stroke, previousRail);
					corner(previousRail, topRule);
					corner(previousRail + stroke, topRule);
					horizontal(topRule, previousRail + 2 * stroke);
				} else {
					horizontal(topRule);
				}
				if (lastCell) {
					vertical(rightRail, top, topBand);
					if (startsRightRail) corner(rightRail, topRule);
				}
				vertical(leftRail, topBand, bottomBand);
				if (hasBottomEdge) {
					// The page projection can make the bottom band's height differ from the top rule.
					corner(leftRail, bottom, bottomStroke);
					if (firstCell) corner(leftRail, bottom, bottomStroke);
					rect(rail, leftRail + stroke, bottom, rightRail - leftRail - stroke, bottomStroke);
				}
				if (lastCell) {
					vertical(rightRail, topBand, bottomBand);
					if (hasBottomEdge) {
						corner(rightRail, bottom, bottomStroke);
						corner(rightRail, bottom, bottomStroke);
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
