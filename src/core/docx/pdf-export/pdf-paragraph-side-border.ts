import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutParagraphBox } from '../layout/result';
import { fillWith } from './pdf-text';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfBoxOriginPx, wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

/** Word paints a paragraph's isolated side rules in one printer-grid rectangle per text line. */
export function paintPageParagraphSideBorders(
	page: PdfVectorPage,
	box: LayoutParagraphBox,
	pageHeightPx: number,
	x: number,
	y: number,
): boolean {
	const frame = box.frame;
	const borders = frame?.borders;
	if (
		!frame ||
		!borders ||
		frame.shading ||
		borders.top ||
		borders.bottom ||
		(!borders.left && !borders.right) ||
		Object.values(borders).some(
			(border) => border.style !== 'solid' || border.compound || border.shadow,
		)
	)
		return false;

	// Word shifts right-to-left paragraph rules by the same device column as their text.
	const origin = wordPdfBoxOriginPx(x) + (box.lines[0]?.rightToLeft ? 96 / 600 : 0);
	const boxHeight = wordPdfPx(pageHeightPx) * 0.75;
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		for (const side of ['left', 'right'] as const) {
			const border = borders[side];
			const stroke = wordPdfBorderPx(border?.widthPx ?? 0);
			if (!border || stroke <= 0 || !fillWith(page, border.color)) continue;
			const extent = border.widthPx + border.spacePx;
			// The paragraph frame already includes Word's horizontal border outset.
			const gap = wordPdfBorderPx(border.spacePx);
			const offset =
				side === 'left'
					? wordPdfPx(frame.leftPx + extent) - gap - stroke
					: wordPdfPx(frame.leftPx + frame.widthPx - extent) + gap;
			const left = wordPdfPageColumnPx(origin + offset, page.width / 0.75) * 0.75;
			const width = native(Math.fround(left + stroke * 0.75) - Math.fround(left));
			for (const [index, line] of box.lines.entries()) {
				const topPx = y + line.yPx;
				const beforePx = index === 0 ? (box.spaceBeforePx ?? 0) : 0;
				const bottomPx = topPx + line.heightPx + (line.spaceAfterPx ?? 0);
				const top = wordPdfPageRowPt(topPx - beforePx, pageHeightPx);
				const bottom = wordPdfPageRowPt(bottomPx, pageHeightPx);
				const height = native(Math.fround(boxHeight - bottom) - Math.fround(boxHeight - top));
				if (height <= 0) continue;
				page.rect(native(left), native(bottom), width, height);
				page.op('f*');
			}
		}
	});
	return true;
}
