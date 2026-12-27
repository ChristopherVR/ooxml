/**
 * collaboration-parts-store.ts: the parts an open deck can reach: those of its own file, and those
 * its rooms hold (`collaboration-parts.ts`).
 */
import { deflateSync } from 'fflate';

import { inflateRawCapped } from '../../../opc/inflate-raw';
import type { ElementCopySource } from '../../core/carried/copy-source';
import { MAX_CARRIED_LENGTH } from '../../core/carried/format';
import { isPartDigest, readManifest } from '../../core/carried/part-manifest';
import type { OwnSource } from '../../core/carried/shared-parts';
import { SourceParts } from '../../core/carried/source-parts';
import { type DeckParts, type RoomParts, YDOC_PARTS_KEY } from './collaboration-parts';
import type { YDocLike } from './collaboration-sync';

export const MANIFEST = 'm:';
export const WANTED = 'w:';
export const BUNDLE = 'b:';

/** The most a peer's entry may hold: more than any room lets in. */
const MAX_BUNDLE_BYTES = 16 * 1024 * 1024;

export const packPart = (text: string): Uint8Array =>
	deflateSync(new TextEncoder().encode(text), { level: 6 });

export function unpackPart(bytes: Uint8Array): string | undefined {
	try {
		const text = inflateRawCapped(bytes, MAX_CARRIED_LENGTH, () => new Error('too large'));
		return new TextDecoder('utf-8', { fatal: true }).decode(text);
	} catch {
		return undefined;
	}
}

/**
 * Remember the file as it is now, if the deck has none yet or it now has `slide`, one that the
 * remembered one lacks. A save changes parts in place; the room goes by what they were before.
 */
export function rememberFile(
	deck: DeckParts,
	source: ElementCopySource | undefined,
	slide?: string,
): void {
	if (!source) return;
	const parts = new SourceParts(source);
	const isNews =
		deck.files.length === 0 ||
		(slide !== undefined && parts.has(slide) && !deck.files.some((file) => file.parts.has(slide)));
	if (isNews) deck.files.push({ source, parts });
}

/** Whether a remembered file has `part`. */
export const ownHas = (deck: DeckParts, part: string): boolean =>
	deck.files.some((file) => file.parts.has(part));

/** The slide part in the first remembered file that has it. */
export const ownSlide = async (deck: DeckParts, part: string): Promise<OwnSource | undefined> =>
	deck.files.find((file) => file.parts.has(part))?.parts.slide(part);

/** See `SourceParts.text`. */
export async function ownText(
	deck: DeckParts,
	digest: string,
	forOthers: boolean,
): Promise<string | null | undefined> {
	let text: string | null | undefined;
	for (const { parts } of deck.files) text ??= await parts.text(digest, forOthers);
	return text;
}

/** Texts of descriptions read already. Every client gets the same text. */
const read = new WeakMap<DeckParts, Map<string, string>>();

/** Take in what the room says about its slides, and the parts it holds. */
export function readRoomParts(ydoc: YDocLike, { slides, deck }: RoomParts): void {
	let texts = read.get(deck);
	if (!texts) read.set(deck, (texts = new Map()));
	const files = new Map(slides.map(({ id, packageFingerprint }) => [id, packageFingerprint]));
	ydoc.getMap(YDOC_PARTS_KEY).forEach((value, key) => {
		const name = key.slice(2);
		if (key.startsWith(BUNDLE)) {
			if (value instanceof Uint8Array && value.length <= MAX_BUNDLE_BYTES && isPartDigest(name))
				deck.bundles.set(name, value);
		} else if (key.startsWith(MANIFEST) && typeof value === 'string') {
			if (texts.get(name) !== value) {
				const manifest = readManifest(value);
				if (!manifest) return;
				texts.set(name, value);
				deck.manifests.set(name, manifest);
			}
			// A client of an earlier release can open another file here, without a word about its parts.
			const file = files.get(name);
			const described = deck.manifests.get(name)?.file;
			if (file && described && file !== described) {
				deck.manifests.delete(name);
				texts.delete(name);
			}
		}
	});
}
