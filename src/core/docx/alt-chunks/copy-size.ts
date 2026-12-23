// How much showing a chunk once copies. Several elements can name the same part, and each shows a
// copy of its own (`adopt.ts`), so the copies are counted before they are made.
import { isPlain } from './adopt';
import type { ReadChunk } from './formats';

/** The objects, list items and pictures one copy of `chunk` makes; counting stops past `most`. */
export function chunkCopySize({ model, media }: ReadChunk, most: number): number {
	let size = media.size;
	const seen = new Set<object>();
	const pending: unknown[] = [
		model.blocks,
		model.footnotes,
		model.endnotes,
		model.comments,
		model.paragraphStyles?.styles,
		model.characterStyles?.styles,
		model.tableStyles?.styles,
		model.numberingCatalog,
	];
	while (pending.length && size <= most) {
		const value = pending.pop();
		if (typeof value !== 'object' || value === null || seen.has(value)) continue;
		const list = Array.isArray(value);
		// Anything else is shared with the source, not copied.
		if (!list && !isPlain(value)) continue;
		seen.add(value);
		size += list ? 1 + value.length : 1;
		for (const item of list ? value : Object.values(value))
			if (typeof item === 'object' && item !== null) pending.push(item);
	}
	return size;
}
