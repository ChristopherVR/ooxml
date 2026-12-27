import type { VisioPackage } from './package';

/**
 * The time one read of a drawing may spend on turning its metafiles and bitmaps into pictures the
 * page can show. All kinds share it, so that pictures alone never use up the read's own deadline.
 */
export const VISIO_PICTURE_TIME = Object.freeze({
	totalMs: 4000,
	/** One metafile, so that a slow one leaves time for the others. */
	metafileMs: 2000,
	/** All bitmaps. Those past it are shown as they are stored. */
	bitmapMs: 2000,
});

/** The most bytes of one metafile that is drawn. */
export const VISIO_METAFILE_BYTES = 16 * 1024 * 1024;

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
