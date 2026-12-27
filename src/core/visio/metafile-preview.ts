import { isMetafilePicture, METAFILE_PICTURE_OPTIONS } from '../drawingml/metafile-picture';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { isCheapMetafile } from './metafile-cost';
import { playedMetafile } from './metafile-played';
import type { VisioImage } from './model';
import type { VisioPackage } from './package';
import { keptPicture, pictureMemory, VISIO_PICTURE_TIME } from './picture-memory';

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

async function draw(
	pkg: VisioPackage,
	part: string,
	toPng: NonNullable<VisioMetafileTreeConverter['toPng']>,
	state: State,
): Promise<VisioImage | undefined> {
	const limits = VISIO_METAFILE_PREVIEW_LIMITS;
	const size = pkg.getPartByteLength(part);
	const timeoutMs = Math.floor(VISIO_PICTURE_TIME.totalMs - pictureMemory(pkg).ms);
	if (size > limits.maxAssetBytes || state.bytes + size > limits.maxTotalBytes || timeoutMs <= 0)
		return undefined;
	const stored = await pkg.readBytes(part);
	state.bytes += stored.byteLength;
	const bytes = playedMetafile(stored);
	if (!isMetafilePicture(bytes) || !isCheapMetafile(bytes)) return undefined;
	const start = performance.now();
	try {
		const png = await toPng(Uint8Array.from(bytes), {
			...METAFILE_PICTURE_OPTIONS,
			dpiScale: SCALE,
			timeoutMs,
		});
		if (!png) return undefined;
		const { mimeType, pixelWidth, pixelHeight } = inspectRasterImageStructure(
			png,
			RASTER_IMAGE_LIMITS,
		);
		state.pixels += pixelWidth * pixelHeight;
		if (mimeType !== 'image/png' || state.pixels > limits.maxPixels) return undefined;
		return { mimeType, pixelWidth, pixelHeight, bytes: png };
	} catch {
		// Damaged, over budget or out of time: the caller shows a file icon.
		return undefined;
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
		result = current.tail.then(() =>
			keptPicture(pkg, 'preview', part, () => draw(pkg, part, toPng, current)),
		);
		current.results.set(part, result);
		current.tail = result.catch(() => undefined);
	}
	return result;
}
