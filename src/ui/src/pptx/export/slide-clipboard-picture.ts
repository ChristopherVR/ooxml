import type { PptxHandler, PptxSlide } from 'ooxml-core/pptx';
import { rasterizeForeignObjectSvg } from './rasterize-foreign-object';
import { rasterResultToPngBlob } from './raster-result-to-blob';
import { embedSymbolFallbackFace } from './svg-file';

/** Render from the copied slide, including its master shapes. The first
 * selected slide need not be visible or mounted on the editor's canvas. */
export async function slideClipboardPicture(
	handler: PptxHandler,
	slides: PptxSlide[],
	index: number,
): Promise<Blob | null> {
	const images = await handler.exportSlides(slides, {
		format: 'svg',
		slideIndices: [index],
		includeHidden: true,
	});
	const bytes = images.get(index);
	if (!bytes) return null;
	const svg = new TextDecoder().decode(bytes);
	// The core SVG exporter writes its native viewport in CSS pixels.
	const box = /^<svg\b[^>]*\bviewBox="0 0 ([^ ]+) ([^"]+)"/u.exec(svg);
	if (!box) return null;
	const w = Number(box[1]);
	const h = Number(box[2]);
	if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) return null;
	// Match a 2x PNG export, capped at a single 4-megapixel clipboard preview.
	const scale = Math.min(2, 2048 / Math.max(w, h));
	const width = Math.max(1, Math.round(w * scale));
	const height = Math.max(1, Math.round(h * scale));
	const canvas = await rasterizeForeignObjectSvg(embedSymbolFallbackFace(svg), width, height);
	return rasterResultToPngBlob({ kind: 'canvas', canvas, strategy: 'vectorSvg', width, height });
}
