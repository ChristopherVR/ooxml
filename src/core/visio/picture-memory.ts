import type { VisioPackage } from './package';

/**
 * The time one read of a drawing may spend on turning its bitmaps into pictures the page can show.
 * Those past it are shown as they are stored. Metafiles have `VISIO_METAFILE_TIME`.
 */
export const VISIO_BITMAP_MS = 2000;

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
	/** Spent by later reads on metafiles that an earlier one had too little time for. */
	againMs?: number;
}

interface Memory {
	/** Spent on pictures, and on bitmaps alone. */
	ms: number;
	bitmapMs: number;
	/** The pages that are read, when not all are. */
	pages?: readonly string[];
	/** Metafiles left out for now, which the next read tries again. */
	open?: Set<string>;
	cache?: VisioPictureCache;
	/** What `cache.againMs` may reach in this read. */
	againMost?: number;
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
	memory.cache = cache;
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
	const result = ((now.get(key) ?? last?.get(key)) as T | undefined) ?? (await make());
	if (result !== undefined) now.set(key, result);
	return result;
}
