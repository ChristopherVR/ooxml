import type { VisioDocument } from 'ooxml-core/visio';
import type { VisioOutput } from 'ooxml-core/visio/ui';
import { writePageSvg } from './export-svg';
import { hasPlainPictures, loadPicturePainter } from './picture-filter';

/** Raster resolution of PNG output and of PDF picture-page fallbacks; large pages are scaled down to the canvas cap. */
export const EXPORT_DPI = 150;
const MAX_CANVAS_SIDE = 4096;

/** Pixel size of a page at `dpi`, scaled down so neither side exceeds the canvas cap. */
export function rasterSize(widthIn: number, heightIn: number, dpi = EXPORT_DPI) {
	const scale = Math.min(dpi, MAX_CANVAS_SIDE / widthIn, MAX_CANVAS_SIDE / heightIn);
	return {
		width: Math.max(1, Math.round(widthIn * scale)),
		height: Math.max(1, Math.round(heightIn * scale)),
	};
}

/** Draw one exported page SVG on a white canvas. Resolves once the image has loaded. */
export async function rasterizePage(
	doc: Document,
	model: VisioDocument,
	pageIndex: number,
	output: VisioOutput,
	dpi = EXPORT_DPI,
	missed?: () => void,
): Promise<HTMLCanvasElement> {
	// A page that does not exist is refused by the export.
	const { width = 1, height = 1 } = model.pages[pageIndex] ?? {};
	const size = rasterSize(width, height, dpi);
	const exported = writePageSvg(model, pageIndex, { output, hairline: width / size.width }, 0);
	const view = doc.defaultView;
	if (!view) throw new Error('Exporting needs a browser window.');
	const svg = hasPlainPictures(exported.svg)
		? await loadPicturePainter().then(
				(painter) => painter.bakedSvg(exported.svg),
				() => exported.svg,
			)
		: exported.svg;
	if (hasPlainPictures(svg)) missed?.();
	const url = view.URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }));
	try {
		const image = new view.Image();
		await new Promise<void>((resolve, reject) => {
			image.onload = () => resolve();
			image.onerror = () => reject(new Error('The page picture could not be drawn.'));
			image.src = url;
		});
		const canvas = doc.createElement('canvas');
		canvas.width = size.width;
		canvas.height = size.height;
		const context = canvas.getContext('2d');
		if (!context) throw new Error('This browser cannot draw the page picture.');
		context.fillStyle = '#ffffff';
		context.fillRect(0, 0, size.width, size.height);
		context.drawImage(image, 0, 0, size.width, size.height);
		return canvas;
	} finally {
		view.URL.revokeObjectURL(url);
	}
}

const blob = (canvas: HTMLCanvasElement, type: string, quality?: number) =>
	new Promise<Blob>((resolve, reject) =>
		canvas.toBlob(
			(result) =>
				result ? resolve(result) : reject(new Error('The picture could not be encoded.')),
			type,
			quality,
		),
	);

/**
 * The current page as a PNG picture, without what does not print, as Visio writes it. `missed` hears
 * of pictures without their blur, sharpening or noise reduction.
 */
export async function exportPagePng(
	doc: Document,
	model: VisioDocument,
	pageIndex: number,
	missed?: () => void,
): Promise<Blob> {
	const canvas = await rasterizePage(doc, model, pageIndex, 'picture', EXPORT_DPI, missed);
	return blob(canvas, 'image/png');
}
