import { isMetafilePicture, METAFILE_PICTURE_OPTIONS } from '../drawingml/metafile-picture';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { playedMetafile } from './metafile-played';
import type { VisioImage } from './model';
import type { VisioPackage } from './package';
import { keptPicture, metafileShare, pictureMemory, VISIO_PICTURE_TIME } from './picture-memory';

/**
 * What drawing the saved previews of one document may cost, beside the time all its pictures share
 * (`VISIO_PICTURE_TIME`).
 */
export const VISIO_METAFILE_PREVIEW_LIMITS = Object.freeze({
	maxAssets: 32,
	maxAssetBytes: 4 * 1024 * 1024,
	maxTotalBytes: 16 * 1024 * 1024,
	maxPixels: 32_000_000,
});
/** Drawn larger than its nominal size, so a preview stays readable when the page is zoomed. */
const SCALE = 3;

interface State {
	results: Map<string, Promise<VisioImage | undefined>>;
	tail: Promise<unknown>;
	bytes: number;
	pixels: number;
}
const states = new WeakMap<VisioPackage, State>();

/**
 * No image when this preview cannot be drawn. Undefined when that is not certain, so that the next
 * read tries again: the converter did not load, or the others left it too little time.
 */
async function draw(
	pkg: VisioPackage,
	part: string,
	converter: VisioMetafileTreeConverter,
	toPng: NonNullable<VisioMetafileTreeConverter['toPng']>,
	state: State,
): Promise<{ image?: VisioImage } | undefined> {
	const limits = VISIO_METAFILE_PREVIEW_LIMITS;
	const size = pkg.getPartByteLength(part);
	if (size > limits.maxAssetBytes) return {};
	const timeoutMs = metafileShare(pkg);
	if (state.bytes + size > limits.maxTotalBytes || !timeoutMs) return undefined;
	const stored = await pkg.readBytes(part);
	state.bytes += stored.byteLength;
	const bytes = playedMetafile(stored);
	if (!isMetafilePicture(bytes)) return {};
	try {
		await converter.load?.();
	} catch {
		return undefined;
	}
	const start = performance.now();
	try {
		const png = await toPng(Uint8Array.from(bytes), {
			...METAFILE_PICTURE_OPTIONS,
			dpiScale: SCALE,
			timeoutMs,
		});
		if (!png) return {};
		const { mimeType, pixelWidth, pixelHeight } = inspectRasterImageStructure(
			png,
			RASTER_IMAGE_LIMITS,
		);
		state.pixels += pixelWidth * pixelHeight;
		if (state.pixels > limits.maxPixels) return undefined;
		return mimeType === 'image/png'
			? { image: { mimeType, pixelWidth, pixelHeight, bytes: png } }
			: {};
	} catch {
		// Damaged, too large or out of time: the caller shows a file icon.
		return performance.now() - start >= VISIO_PICTURE_TIME.metafileMs ? {} : undefined;
	} finally {
		pictureMemory(pkg).ms += performance.now() - start;
	}
}

/**
 * The EMF or WMF preview saved with an embedded object, drawn as a PNG by the host's converter.
 * Each part is drawn once, one at a time, under the budgets of the document.
 */
export async function drawMetafilePreview(
	pkg: VisioPackage,
	part: string,
	converter: VisioMetafileTreeConverter,
): Promise<VisioImage | undefined> {
	const { toPng } = converter;
	if (!toPng) return undefined;
	let state = states.get(pkg);
	if (!state) {
		state = { results: new Map(), tail: Promise.resolve(), bytes: 0, pixels: 0 };
		states.set(pkg, state);
	}
	const current = state;
	let result = current.results.get(part);
	if (!result) {
		if (current.results.size >= VISIO_METAFILE_PREVIEW_LIMITS.maxAssets) return undefined;
		result = current.tail.then(async () => {
			const kept = await keptPicture(pkg, 'preview', part, () =>
				draw(pkg, part, converter, toPng, current),
			);
			return kept?.image;
		});
		current.results.set(part, result);
		current.tail = result.catch(() => undefined);
	}
	return result;
}
