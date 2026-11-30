import { PdfVectorPage, renderPdfSlideScene, type PdfFontSet } from 'ooxml-core/pdf/write';
import type { DisplayItem } from './pdf-vector-display-list';

export function paintSlide(
	items: readonly DisplayItem[],
	options: {
		canvasWidth: number;
		canvasHeight: number;
		pageWidth: number;
		pageHeight: number;
		fonts?: PdfFontSet;
	},
) {
	const page = new PdfVectorPage(options.pageWidth, options.pageHeight);
	const sx = options.pageWidth / options.canvasWidth;
	const sy = options.pageHeight / options.canvasHeight;
	page.concat([sx, 0, 0, -sy, 0, options.pageHeight]);
	return {
		page,
		diagnostics: renderPdfSlideScene(page, { items, fonts: options.fonts }).diagnostics,
	};
}
