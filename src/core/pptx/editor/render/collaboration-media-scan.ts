/**
 * collaboration-media-scan.ts: which media tokens a collaboration room still refers to.
 *
 * Used before new bytes are added to `pptx:media`, so the entries of pictures nobody uses
 * any more (a replaced deck, a deleted picture) do not count against the room's budget and
 * do not reach the next joiner. The files the slides hold as text do count, so the walk measures
 * those as well. It is structural (no `yjs` import): maps, arrays and text, whose formatting
 * attributes can name a picture too.
 */

import { isAssetRefKey, YDOC_ASSETS_KEY } from './collaboration-assets';
import type { YDocLike } from './collaboration-sync';

const TOKENS = /ooxml-media:([0-9a-f]{32})/gu;

/** A file up to this length is part of the slide it is on. */
export const MAX_UNCOUNTED_FILE = 16 * 1024;

interface Walkable {
	forEach?: (cb: (value: unknown, key: unknown) => void) => void;
	toArray?: () => unknown[];
	toDelta?: () => { insert?: unknown; attributes?: Record<string, unknown> }[];
}

/** What the slides and assets of a room use. */
export interface RoomFiles {
	/** The ids of every media token in them. */
	readonly ids: Set<string>;
	/** Characters of the files they hold as text. */
	text: number;
	/** The assets the elements name. */
	readonly assets: Set<string>;
}

function collect(text: string, into: RoomFiles, isUsed = true): void {
	if (isUsed && text.includes('ooxml-media:')) {
		for (const match of text.matchAll(TOKENS)) {
			into.ids.add(match[1]!);
		}
	}
	if (text.length > MAX_UNCOUNTED_FILE && /^\{"v":1,|(?:^|")data:|"carriedParts":/u.test(text)) {
		into.text += text.length;
	}
}

function walk(value: unknown, into: RoomFiles, depth: number): void {
	if (typeof value === 'string') {
		collect(value, into);
		return;
	}
	if (typeof value !== 'object' || value === null || depth > 64) {
		return;
	}
	const node = value as Walkable;
	if (typeof node.toDelta === 'function') {
		for (const op of node.toDelta()) {
			for (const attribute of Object.values(op.attributes ?? {})) {
				walk(attribute, into, depth + 1);
			}
		}
		return;
	}
	if (typeof node.toArray === 'function') {
		for (const item of node.toArray()) {
			walk(item, into, depth + 1);
		}
		return;
	}
	if (typeof node.forEach === 'function') {
		node.forEach((item, key) => {
			if (typeof item === 'string' && typeof key === 'string' && isAssetRefKey(key)) {
				into.assets.add(item);
			}
			walk(item, into, depth + 1);
		});
	}
}

/** The files in the room's slides and assets. */
export function filesInUse(doc: YDocLike): RoomFiles {
	const files: RoomFiles = { ids: new Set(), text: 0, assets: new Set() };
	walk(doc.getArray('pptx:slides'), files, 0);
	// An asset outlives its element. Its text is still in the room; the bytes it names need not be.
	doc.getMap(YDOC_ASSETS_KEY).forEach((value, key) => {
		if (typeof value === 'string') {
			collect(value, files, files.assets.has(key));
		}
	});
	return files;
}
