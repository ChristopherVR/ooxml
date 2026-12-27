import type { VisioImage } from 'ooxml-core/visio';
import type { PictureFilterRequest, PictureFilterResponse } from './picture-filter-worker';

/** Pixels of all filtered pictures of one page, as their file headers state them. */
export const MAX_FILTERED_PIXELS = 40_000_000;

/** What takes the place of the stored picture. */
export type FilteredPixels = NonNullable<PictureFilterResponse>;

/** One picture with one setting of the cells, worked out once for all who hold it. */
export interface FilterWork {
	readonly image: VisioImage;
	/** Settles with nothing when the picture could not be filtered or nobody holds it any more. */
	readonly done: Promise<FilteredPixels | undefined>;
	result?: FilteredPixels;
	settled: boolean;
	settle(result?: FilteredPixels): void;
	holders: number;
	/** Arrays known to have the bytes of `image`: every edit reads the drawing into new ones. */
	readonly same: WeakSet<Uint8Array>;
}

/** The pictures one page needs, kept until `dropFiltered`. */
export interface FilterHold {
	readonly works: Set<FilterWork>;
	pixels: number;
}
export const filterHold = (): FilterHold => ({ works: new Set(), pixels: 0 });

const works = new Set<FilterWork>();
let worker: Worker | undefined;
let current: FilterWork | undefined;
/** The worker has answered once; one that fails before that cannot start here, so none is tried again. */
let answered = false;
let unavailable = false;

function sameBytes(work: FilterWork, bytes: Uint8Array): boolean {
	const known = work.image.bytes;
	if (work.same.has(bytes)) return true;
	if (known.length !== bytes.length) return false;
	for (let i = 0; i < bytes.length; i++) if (known[i] !== bytes[i]) return false;
	work.same.add(bytes);
	return true;
}

/** The work on a picture with these bytes and cells, wherever on the page or in the drawing. */
export function findFiltered(image: VisioImage): FilterWork | undefined {
	for (const work of works)
		if (
			(['mimeType', 'blur', 'sharpen', 'denoise'] as const).every(
				(name) => (work.image[name] ?? 0) === (image[name] ?? 0),
			) &&
			sameBytes(work, image.bytes)
		)
			return work;
	return undefined;
}

/**
 * Holds the filtered picture and has it worked out unless it is already; nothing for a picture that
 * stays plain: one drawn from an SVG, one past the pixels of a page, or without worker support.
 */
export function takeFiltered(image: VisioImage, hold: FilterHold): FilterWork | undefined {
	if (
		unavailable ||
		image.mimeType === 'image/svg+xml' ||
		typeof Worker === 'undefined' ||
		typeof OffscreenCanvas === 'undefined'
	)
		return undefined;
	let work = findFiltered(image);
	if (work && hold.works.has(work)) return work;
	const pixels = image.pixelWidth * image.pixelHeight;
	if (hold.pixels + pixels > MAX_FILTERED_PIXELS) return undefined;
	if (!work) {
		let resolve!: (result?: FilteredPixels) => void;
		const created: FilterWork = {
			image,
			done: new Promise<FilteredPixels | undefined>((done) => (resolve = done)),
			settled: false,
			settle(result) {
				if (result) created.result = result;
				created.settled = true;
				resolve(result);
			},
			holders: 0,
			same: new WeakSet([image.bytes]),
		};
		works.add((work = created));
	}
	hold.pixels += pixels;
	hold.works.add(work);
	work.holders++;
	next();
	return work;
}

/**
 * Lets go of the pictures. One that nobody took again by the end of this task is forgotten, and its
 * work stopped: a page drawn anew after an edit takes it at once.
 */
export function dropFiltered(hold: FilterHold): void {
	if (!hold.works.size) return;
	for (const work of hold.works) work.holders--;
	hold.works.clear();
	hold.pixels = 0;
	queueMicrotask(() => {
		for (const work of works) {
			if (work.holders) continue;
			works.delete(work);
			work.settle(work.result);
			if (work === current) stop();
		}
		next();
	});
}

function stop(): void {
	worker?.terminate();
	worker = undefined;
	current = undefined;
}

function finish(result?: FilteredPixels): void {
	const work = current;
	current = undefined;
	work?.settle(result);
	next();
}

/** No picture will be worked out: each stays plain. */
function giveUp(): void {
	unavailable = true;
	stop();
	for (const work of works) if (!work.settled) work.settle();
}

/** One picture at a time, in the order of the page. The worker ends with the last one. */
function next(): void {
	if (current) return;
	current = [...works].find((work) => !work.settled);
	if (!current) return stop();
	const { bytes, mimeType, pixelWidth, pixelHeight } = current.image;
	const { blur = 0, sharpen = 0, denoise = 0 } = current.image;
	try {
		if (!worker) {
			const started = new Worker(new URL('./picture-filter-worker.js', import.meta.url), {
				type: 'module',
			});
			worker = started;
			started.onmessage = ({ data }: MessageEvent<PictureFilterResponse>) => {
				if (started !== worker) return;
				answered = true;
				finish(data ?? undefined);
			};
			started.onerror = (event) => {
				event.preventDefault();
				if (started !== worker) return;
				if (!answered) return giveUp();
				started.terminate();
				worker = undefined;
				finish();
			};
		}
		worker.postMessage({
			bytes,
			mimeType,
			pixelWidth,
			pixelHeight,
			filter: { blur, sharpen, denoise },
		} satisfies PictureFilterRequest);
	} catch {
		if (answered) finish();
		else giveUp();
	}
}
