import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutCellBorders } from '../layout/input';
import { cssRgba } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfPageBaselinePx, wordPdfPageColumnPx } from './pdf-word-baseline';

/** Word joins matching solid edges of a one-cell nested table with overlapping corner squares. */
export function paintNestedCellBorder(
	page: PdfVectorPage,
	pageHeightPx: number,
	x: number,
	y: number,
	width: number,
	height: number,
	borders: LayoutCellBorders | undefined,
): boolean {
	const top = borders?.top;
	if (!top || top.style !== 'solid' || top.compound || top.widthPx <= 0) return false;
	if (
		![borders?.left, borders?.bottom, borders?.right].every(
			(side) =>
				side?.style === 'solid' &&
				!side.compound &&
				side.color === top.color &&
				side.widthPx === top.widthPx,
		)
	)
		return false;
	const rgba = cssRgba(top.color);
	if (rgba?.a !== 1) return false;
	const pt = 0.75;
	const stroke = wordPdfBorderPx(top.widthPx) * pt;
	const pageX = (positionPx: number) => wordPdfPageColumnPx(positionPx, page.width / pt) * pt;
	const left = pageX(x);
	const end = pageX(wordPdfPx(x) + wordPdfPx(width));
	const pageY = (positionPx: number) =>
		pageHeightPx - wordPdfPageBaselinePx(positionPx, pageHeightPx);
	const high = pageY(y) * pt;
	const low = pageY(y + height) * pt;
	if (!(stroke > 0) || end - left < 2 * stroke || high - low < 2 * stroke) return false;
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		page.fillColor(rgba.r, rgba.g, rgba.b);
		const fill = (x: number, y: number, width: number, height: number) => {
			page.rect(native(x), native(y), native(width), native(height));
			page.op('f*');
		};
		const corner = (x: number, y: number) => {
			fill(x, y, stroke, stroke);
			fill(x, y, stroke, stroke);
		};
		const horizontal = (y: number) => fill(left + stroke, y, end - left - 2 * stroke, stroke);
		const vertical = (x: number) => fill(x, low + stroke, stroke, high - low - 2 * stroke);
		const right = end - stroke;
		corner(left, high - stroke);
		horizontal(high - stroke);
		corner(right, high - stroke);
		vertical(left);
		corner(left, low);
		horizontal(low);
		vertical(right);
		corner(right, low);
	});
	return true;
}
