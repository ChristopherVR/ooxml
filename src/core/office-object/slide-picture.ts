import { exportDeckSvg, PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import { decodeBase64 } from '../digest/base64';
import { applyImagePathPatches } from '../pptx/editor/loader/element-patch-walker';
import { collectImagePaths } from '../pptx/editor/loader/load-content-helpers';
import {
	MAX_PICTURE_BYTES,
	nestedSvg,
	rasterType,
	svgDocument,
	type OfficeObjectPicture,
} from './svg';

/** PowerPoint gives a new presentation object half the size of its slide. */
const SCALE = 0.5;
const TIME_LIMIT_MS = 10_000;
/** More than any real deck unpacks to that is embedded in another file of 32 MB. */
const LIMITS = { maxUncompressedBytes: 200 * 1024 * 1024, maxEntries: 5_000 };

/** Resolve only the displayed slide, while its handler still owns the package. */
async function withPictures(
	handler: PptxHandler,
	slide: PptxSlide,
	deadline: number,
): Promise<PptxSlide> {
	const { refs } = collectImagePaths([slide]);
	const pictures = refs.filter((ref) => ref.field !== 'modelData');
	const urls = new Map<string, string>();
	let left = MAX_PICTURE_BYTES;
	for (const path of new Set(pictures.map((ref) => ref.path))) {
		if (left <= 0 || Date.now() >= deadline) break;
		const url = await handler.getImageData(path);
		if (!url?.startsWith('data:image/')) continue;
		const start = url.indexOf(',') + 1;
		const padding = url.endsWith('==') ? 2 : url.endsWith('=') ? 1 : 0;
		const bytes = ((url.length - start) * 3) / 4 - padding;
		if (!start || bytes <= 0 || bytes > left) continue;
		// Check the format from the header without decoding a second copy of a large picture.
		if (/^data:image\/(?:png|jpe?g|gif|bmp|webp);/u.test(url)) {
			const header = decodeBase64(url.slice(start, start + 16));
			if (!header || !rasterType(header)) continue;
		}
		left -= bytes;
		urls.set(path, url);
	}
	return { ...slide, elements: applyImagePathPatches(slide.elements, urls, pictures) };
}

/** The first slide of a presentation that is not hidden, else its first slide. */
export async function slidePicture(bytes: Uint8Array): Promise<OfficeObjectPicture> {
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer, {
			limits: LIMITS,
			preferDataUrls: true,
		});
		const index = Math.max(
			0,
			data.slides.findIndex((slide) => !slide.hidden),
		);
		const area = { x: 0, y: 0, w: data.width * SCALE, h: data.height * SCALE };
		const selected = data.slides[index];
		if (!selected) return svgDocument('', area);
		const deadline = Date.now() + TIME_LIMIT_MS;
		data.slides[index] = await withPictures(handler, selected, deadline);
		const { svgs, warnings } = await exportDeckSvg(data, {
			slideIndices: [index],
			includeHidden: true,
			timeLimitMs: Math.max(0, deadline - Date.now()),
		});
		const slide = svgs[0] ?? '';
		const picture = svgDocument(nestedSvg(slide, area), area);
		if (warnings.length) picture.warnings = warnings.map(({ message }) => message);
		return picture;
	} finally {
		handler.dispose?.();
	}
}
