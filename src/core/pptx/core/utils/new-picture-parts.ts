/**
 * The media parts that saves made for new pictures, by content.
 *
 * A picture the user added is new to every save until the deck is opened again, and a shared
 * session hands each save its data again. The parts are remembered with the open package, so that
 * a picture gets the part it already has there instead of one more copy at each save.
 */
import type JSZip from 'jszip';

interface NewPicturePart {
	readonly bytes: Uint8Array;
	readonly path: string;
	/** The entry the package had at `path` then: another one can hold something else. */
	readonly part: JSZip.JSZipObject;
}

const partsOf = new WeakMap<JSZip, Map<string, NewPicturePart[]>>();

/**
 * The part of `zip` with a new picture's bytes: the one an identical picture got from this save or
 * an earlier one, or a part that is written at the path `allocate` gives.
 */
export function newPicturePart(
	zip: JSZip,
	bytes: Uint8Array,
	extension: string,
	allocate: () => string,
): string {
	const byContent = partsOf.get(zip) ?? new Map<string, NewPicturePart[]>();
	partsOf.set(zip, byContent);
	const key = `${extension.toLowerCase()}:${bytes.length}:${fnv1a(bytes)}`;
	const parts = (byContent.get(key) ?? []).filter(({ path, part }) => zip.file(path) === part);
	byContent.set(key, parts);
	const known = parts.find((candidate) => sameBytes(candidate.bytes, bytes));
	if (known) return known.path;
	const path = allocate();
	zip.file(path, bytes);
	const part = zip.file(path);
	if (part) parts.push({ bytes, path, part });
	return path;
}

/**
 * The parts that saves made for the sounds, videos and embedded files of a shared session, with the
 * posters of clips. The session carries such an item itself and never names its part, so a part of these that nothing
 * shows can go. A picture of the deck is named by its part and stays (`save-picture-media`).
 */
const clipPartsOf = new WeakMap<JSZip, Set<string>>();

export function noteClipPart(zip: JSZip, path: string): void {
	clipPartsOf.set(zip, (clipPartsOf.get(zip) ?? new Set()).add(path));
}

export function clipParts(zip: JSZip): ReadonlySet<string> {
	return clipPartsOf.get(zip) ?? new Set();
}

/**
 * The ink parts whose strokes the model holds: a save writes them again from the element, so a
 * shared session may drop one that nothing shows, unlike a part it could not rebuild.
 */
const inkPartsOf = new WeakMap<JSZip, Set<string>>();

export function noteInkPart(zip: JSZip, path: string): void {
	inkPartsOf.set(zip, (inkPartsOf.get(zip) ?? new Set()).add(path));
}

export function inkParts(zip: JSZip): ReadonlySet<string> {
	return inkPartsOf.get(zip) ?? new Set();
}

/** `previous` was saved and opened again as `next`, where its parts have the names they had. */
export function continueNewPictureParts(previous: JSZip, next: JSZip): void {
	const continued = new Map<string, NewPicturePart[]>();
	for (const [key, parts] of partsOf.get(previous) ?? []) {
		const found = parts.flatMap(({ bytes, path, part }) => {
			const now = previous.file(path) === part ? next.file(path) : null;
			return now ? [{ bytes, path, part: now }] : [];
		});
		if (found.length > 0) continued.set(key, found);
	}
	if (continued.size > 0) partsOf.set(next, continued);
	for (const path of clipParts(previous)) if (next.file(path)) noteClipPart(next, path);
	for (const path of inkParts(previous)) if (next.file(path)) noteInkPart(next, path);
}

function fnv1a(bytes: Uint8Array): number {
	let hash = 0x811c9dc5;
	for (const byte of bytes) {
		hash ^= byte;
		hash = Math.imul(hash, 0x01000193) >>> 0;
	}
	return hash;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	return a.length === b.length && a.every((byte, index) => byte === b[index]);
}
