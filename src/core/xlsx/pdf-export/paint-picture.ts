import { rotateDelta } from '../../geometry/element-transform';
import {
	collectSvgImages,
	drawSvgSubtree,
	optimizePdfPicture,
	parseSvgMarkup,
	pdfDataPictureResource,
	PdfFallback,
	pdfPictureResource,
	PDF_SVG_NOTES,
	viewBoxMatrix,
	type PdfFontSet,
	type PdfImageResource,
	type PdfOptimizeOptions,
} from '../../pdf/write';
import type { PixelBox } from '../layout/anchors';
import type { DrawingObject } from '../model';
import type { WorksheetDrawing } from './paint-drawing';

export async function prepareWorksheetPicture(
	drawing: Extract<DrawingObject, { kind: 'image' }>,
	parts: ReadonlyMap<string, Uint8Array> | undefined,
	box: PixelBox,
	fonts: PdfFontSet,
	optimize: PdfOptimizeOptions,
	onDownsampled?: () => void,
): Promise<WorksheetDrawing['paint'] | undefined> {
	const vector = parts?.get(drawing.svgPartName ?? drawing.partName);
	let svg =
		vector && (drawing.svgPartName || drawing.contentType === 'image/svg+xml')
			? await parseSvgMarkup(new TextDecoder().decode(vector))
			: undefined;
	if (svg && !svg.hasAttribute('viewBox')) {
		const width = Number(svg.getAttribute('width'));
		const height = Number(svg.getAttribute('height'));
		if (Number.isFinite(width + height) && width > 0 && height > 0)
			svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
		else svg = undefined;
	}
	const images = new Map<string, PdfImageResource>();
	if (svg) {
		for (const href of collectSvgImages(svg)) {
			const image = pdfDataPictureResource(href);
			if (image) images.set(href, image);
		}
	}
	const bytes = parts?.get(drawing.partName);
	let image = bytes && pdfPictureResource(bytes);
	if (!svg && !image) return undefined;
	let downsampled = false;
	if (image && optimize.optimizeFor === 'minimumSize') {
		const optimized = await optimizePdfPicture(image, box.w, box.h, optimize);
		image = optimized.resource;
		downsampled = optimized.downsampled;
	}
	const crop = drawing.crop;
	const left = crop?.cropLeft ?? 0;
	const top = crop?.cropTop ?? 0;
	const width = box.w / Math.max(0.01, 1 - left - (crop?.cropRight ?? 0));
	const height = box.h / Math.max(0.01, 1 - top - (crop?.cropBottom ?? 0));
	return (page, x, y, warn) => {
		if (drawing.effects?.length || drawing.shadow || drawing.line)
			warn('Some worksheet picture effects were left out.');
		page.save();
		if (drawing.rotation || drawing.flipH || drawing.flipV) {
			const { x: cos, y: sin } = rotateDelta(1, 0, -(drawing.rotation ?? 0));
			const flipX = drawing.flipH ? -1 : 1;
			const flipY = drawing.flipV ? -1 : 1;
			page.concat([
				cos * flipX,
				sin * flipX,
				-sin * flipY,
				cos * flipY,
				x + box.w / 2,
				y + box.h / 2,
			]);
			x = -box.w / 2;
			y = -box.h / 2;
		}
		page.rect(x, y, box.w, box.h);
		page.op('W n');
		if (svg) {
			try {
				page.paint(() => {
					page.save();
					page.concat([1, 0, 0, 1, x - left * width, y - top * height]);
					page.concat(viewBoxMatrix(svg, width, height));
					for (const note of drawSvgSubtree(page, svg, images, fonts)) warn(PDF_SVG_NOTES[note]);
					page.restore();
				});
				page.restore();
				return;
			} catch (error) {
				if (!(error instanceof PdfFallback)) throw error;
				if (!image) warn(`A worksheet SVG picture was left out (${error.message}).`);
			}
		}
		if (image) {
			page.concat([width, 0, 0, -height, x - left * width, y - top * height + height]);
			page.drawImage(image);
			if (downsampled) {
				onDownsampled?.();
				downsampled = false;
			}
		}
		page.restore();
	};
}
