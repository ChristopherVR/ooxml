import type { VisioPackage } from './package';

/**
 * The time one read of a drawing may spend on turning its metafiles and bitmaps into pictures the
 * page can show. All kinds share it, so that pictures alone never use up the read's own deadline.
 */
export const VISIO_PICTURE_TIME = Object.freeze({
	totalMs: 4000,
	/** One metafile. The converter stops at it, also within a record. */
	metafileMs: 2000,
	/** What a metafile may take at least while there is time left. */
	leastMs: 50,
	/** All bitmaps. Those past it are shown as they are stored. */
	bitmapMs: 2000,
});

/** The most bytes of one metafile that is drawn. */
export const VISIO_METAFILE_BYTES = 16 * 1024 * 1024;

/**
 * The pixels of the pictures inside metafiles. A small file can hold a very large one, so they
 * count beside the bytes of the markup.
 */
export const VISIO_METAFILE_PIXELS = Object.freeze({
	/** The different pictures of one metafile, together. */
	metafile: 32_000_000,
	/** Those of all metafiles of a document, each metafile counted once. */
	document: 64_000_000,
});

/**
 * Pictures of the last read by the part they came from. An editor reads the drawing again after
 * every change, and without this every metafile and bitmap was converted again.
 */
export interface VisioPictureCache {
	entries?: Map<string, unknown>;
}

interface Memory {
	ms: number;
	bitmapMs: number;
	last?: Map<string, unknown>;
	now?: Map<string, unknown>;
}
const memories = new WeakMap<VisioPackage, Memory>();

/** The clock and the kept pictures of the read that opened `pkg`. */
export function pictureMemory(pkg: VisioPackage): Memory {
	let memory = memories.get(pkg);
	if (!memory) memories.set(pkg, (memory = { ms: 0, bitmapMs: 0 }));
	return memory;
}

/**
 * The time the next metafile may take, or 0 when none is left. It is at most half of what is left,
 * so that however many slow ones come first, an ordinary one behind them is still drawn.
 */
export function metafileShare(pkg: VisioPackage): number {
	const { totalMs, metafileMs, leastMs } = VISIO_PICTURE_TIME;
	const left = totalMs - pictureMemory(pkg).ms;
	return left > 0 ? Math.floor(Math.min(metafileMs, Math.max(leastMs, left / 2))) : 0;
}

/** Lets a read of `pkg` take over the pictures of the read before it, and keep its own. */
export function usePictureCache(pkg: VisioPackage, cache: VisioPictureCache): void {
	const memory = pictureMemory(pkg);
	if (cache.entries) memory.last = cache.entries;
	memory.now = cache.entries = new Map();
}

/**
 * What `make` gives for a part, or what it gave in the last read when the part is the same: judged
 * by its declared CRC-32 and size, like the parts of a `VisioDocumentCache`. Undefined is not kept.
 */
export async function keptPicture<T>(
	pkg: VisioPackage,
	kind: string,
	part: string,
	make: () => Promise<T | undefined>,
): Promise<T | undefined> {
	const { last, now } = pictureMemory(pkg);
	if (!now) return make();
	const key = `${kind}\0${part}\0${pkg.printOf(part)}`;
	const result = (last?.get(key) as T | undefined) ?? (await make());
	if (result !== undefined) now.set(key, result);
	return result;
}
