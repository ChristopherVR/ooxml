import { exportDeckSvg, PptxHandler } from 'ooxml-core/pptx';
import { nestedSvg, svgDocument, type OfficeObjectPicture } from './svg';

/** PowerPoint gives a new presentation object half the size of its slide. */
const SCALE = 0.5;
const TIME_LIMIT_MS = 10_000;
/** More than any real deck unpacks to that is embedded in another file of 32 MB. */
const LIMITS = { maxUncompressedBytes: 200 * 1024 * 1024, maxEntries: 5_000 };

/** The first slide of a presentation that is not hidden, else its first slide. */
export async function slidePicture(bytes: Uint8Array): Promise<OfficeObjectPicture> {
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer, { limits: LIMITS });
		const shown = data.slides.findIndex((slide) => !slide.hidden);
		const area = { x: 0, y: 0, w: data.width * SCALE, h: data.height * SCALE };
		if (!data.slides.length) return svgDocument('', area);
		const { svgs } = await exportDeckSvg(data, {
			slideIndices: [Math.max(0, shown)],
			includeHidden: true,
			timeLimitMs: TIME_LIMIT_MS,
		});
		const slide = svgs[0] ?? '';
		return svgDocument(nestedSvg(slide.slice(slide.indexOf('<svg')), area), area);
	} finally {
		handler.dispose?.();
	}
}
