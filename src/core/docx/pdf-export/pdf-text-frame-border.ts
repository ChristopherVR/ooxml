import type { LayoutParagraphBox } from '../layout/result';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { cssRgba, wordPdfColorChannel } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

/** Solid paragraph borders in page-anchored text frames use Word's printer geometry. */
export function paintPageTextFrameBorders(
	page: PdfVectorPage,
	box: LayoutParagraphBox,
	pageHeight: number,
	x: number,
	y: number,
): boolean {
	const frame = box.frame;
	const sides = frame?.borders;
	const first = box.lines[0];
	const last = box.lines.at(-1);
	if (!frame || !sides?.left || !sides.right || frame.shading || !first || !last) return false;
	const { left, right, top, bottom } = sides;
	if (
		Object.values(sides).some(
			(border) =>
				border.style !== 'solid' ||
				border.compound ||
				border.shadow ||
				border.color !== left.color ||
				border.widthPx !== left.widthPx,
		)
	)
		return false;
	const color = cssRgba(left.color) ?? { r: 0, g: 0, b: 0, a: 1 };
	const strokePx = wordPdfBorderPx(left.widthPx);
	if (!color.a || strokePx <= 0) return true;
	const pt = 0.75;
	const stroke = strokePx * pt;
	const outset = (12 * 96) / 600;
	const extent = (gap: number) => strokePx + wordPdfBorderPx(gap);
	const leftIndent = frame.leftPx + left.widthPx + left.spacePx;
	const rightIndent = frame.leftPx + frame.widthPx - right.widthPx - right.spacePx;
	const column = (px: number) => wordPdfPageColumnPx(x + px, page.width / pt) * pt;
	const leftEdge = column(wordPdfPx(leftIndent) - outset - extent(left.spacePx));
	const rightRail = column(wordPdfPx(rightIndent) + outset + extent(right.spacePx) - strokePx);
	const row = (px: number) => wordPdfPageRowPt(px, pageHeight);
	const topPx = wordPdfPx(y + first.yPx) - (top ? extent(top.spacePx) : 0);
	const endPx = bottom
		? wordPdfPx(y + last.yPx) +
			wordPdfPx(last.heightPx) +
			wordPdfPx(last.spaceAfterPx ?? 0) +
			extent(bottom.spacePx)
		: wordPdfPx(y + last.yPx + last.heightPx + (last.spaceAfterPx ?? 0));
	const native = (value: number) => Number(value.toPrecision(5));
	const height = wordPdfPx(pageHeight) * pt;
	const span = (high: number, low: number) =>
		Math.fround(height - low) - Math.fround(height - high);
	inWordPdfPagePoints(page, pageHeight, () => {
		if (color.r === color.g && color.g === color.b) page.op(`${wordPdfColorChannel(color.r)} g`);
		else
			page.fillColor(
				wordPdfColorChannel(color.r),
				wordPdfColorChannel(color.g),
				wordPdfColorChannel(color.b),
			);
		const rect = (left: number, bottom: number, width: number, height: number) => {
			if (width <= 0 || height <= 0) return;
			page.rect(native(left), native(bottom), native(width), native(height));
			page.op('f*');
		};
		const band = (bottom: number) => {
			// Word paints the horizontal and vertical corner fills separately.
			for (let pass = 0; pass < 2; pass++) rect(leftEdge, bottom, stroke, stroke);
			rect(leftEdge + stroke, bottom, rightRail - leftEdge - stroke, stroke);
			for (let pass = 0; pass < 2; pass++) rect(rightRail, bottom, stroke, stroke);
		};
		if (top) band(row(topPx + strokePx));
		let upperEdge = row(topPx + (top ? strokePx : 0));
		for (let index = 0; index < box.lines.length; index++) {
			const next = box.lines[index + 1];
			const lowerEdge = next ? row(y + next.yPx) : row(endPx - (bottom ? strokePx : 0));
			if (!next && bottom) band(row(endPx));
			const length = span(upperEdge, lowerEdge);
			rect(leftEdge, lowerEdge, stroke, length);
			rect(rightRail, lowerEdge, stroke, length);
			upperEdge = lowerEdge;
		}
	});
	return true;
}
