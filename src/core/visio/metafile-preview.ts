import { isMetafilePicture, METAFILE_PICTURE_OPTIONS } from '../drawingml/metafile-picture';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { playedMetafile } from './metafile-played';
import type { VisioImage } from './model';
import type { VisioPackage } from './package';
import { drawInTurns, timed, VISIO_METAFILE_TIME, type MetafileJob } from './metafile-schedule';
import { keptPicture } from './picture-memory';

/**
 * What drawing the saved previews of one document may cost, beside the time all its pictures share
 * (`VISIO_METAFILE_TIME`).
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
	results: Map<string, VisioImage | undefined>;
	tail: Promise<unknown>;
	/** Read once however often they are tried. */
	stored: Map<string, Uint8Array>;
	bytes: number;
	pixels: number;
}
const states = new WeakMap<VisioPackage, State>();
function stateOf(pkg: VisioPackage): State {
	let state = states.get(pkg);
	if (!state) {
		state = {
			results: new Map(),
			tail: Promise.resolve(),
			stored: new Map(),
			bytes: 0,
			pixels: 0,
		};
		states.set(pkg, state);
	}
	return state;
}

/** No image when this preview cannot be drawn, undefined when a later try might draw it. */
async function draw(
	pkg: VisioPackage,
	{ part, size }: MetafileJob,
	converter: VisioMetafileTreeConverter,
	toPng: NonNullable<VisioMetafileTreeConverter['toPng']>,
	ms: number,
): Promise<{ image?: VisioImage } | undefined> {
	const limits = VISIO_METAFILE_PREVIEW_LIMITS;
	const state = stateOf(pkg);
	if (size > limits.maxAssetBytes) return {};
	if (!ms) return undefined;
	let bytes = state.stored.get(part);
	if (!bytes) {
		if (state.stored.size >= limits.maxAssets || state.bytes + size > limits.maxTotalBytes)
			return undefined;
		state.bytes += size;
		bytes = playedMetafile(await pkg.readBytes(part));
		state.stored.set(part, bytes);
	}
	const metafile = bytes;
	if (!isMetafilePicture(metafile)) return {};
	try {
		await converter.load?.();
	} catch {
		return undefined;
	}
	const started = Date.now();
	try {
		const png = await timed(pkg, () =>
			toPng(Uint8Array.from(metafile), {
				...METAFILE_PICTURE_OPTIONS,
				dpiScale: SCALE,
				timeoutMs: ms,
			}),
		);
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
		return Date.now() - started < ms || ms >= VISIO_METAFILE_TIME.fullMs ? {} : undefined;
	}
}

/** Draws a preview within `ms`; false when that was not enough. */
export async function attemptPreview(
	pkg: VisioPackage,
	job: MetafileJob,
	converter: VisioMetafileTreeConverter,
	ms: number,
): Promise<boolean> {
	const { toPng } = converter;
	if (!toPng) return true;
	const kept = await keptPicture(pkg, 'preview', job.part, () =>
		draw(pkg, job, converter, toPng, ms),
	);
	if (kept) stateOf(pkg).results.set(job.part, kept.image);
	return !!kept;
}

/**
 * The EMF or WMF preview saved with an embedded object, drawn as a PNG by the host's converter.
 * Each part is drawn once, one at a time, under the budgets of the document. Most are drawn ahead
 * with the other metafiles (`prepare-metafiles.ts`).
 */
export async function drawMetafilePreview(
	pkg: VisioPackage,
	part: string,
	converter: VisioMetafileTreeConverter,
): Promise<VisioImage | undefined> {
	const state = stateOf(pkg);
	const run = state.tail.then(async () => {
		if (!state.results.has(part)) {
			const job = { part, size: pkg.getPartByteLength(part) };
			await drawInTurns(pkg, 'preview', [job], (item, ms) =>
				attemptPreview(pkg, item, converter, ms),
			);
			if (!state.results.has(part)) state.results.set(part, undefined);
		}
		return state.results.get(part);
	});
	state.tail = run.catch(() => undefined);
	return run;
}
