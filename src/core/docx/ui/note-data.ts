// The notes a `noteParts` attribute holds. A co-author's editor can put any text there, so whatever
// is no note is left out before anything reads its blocks.
import type { DocumentModel, Note } from '../model';
import { isBlock } from './block-structure';
import { checkedBlocks } from './story-data';

export const NOTE_KINDS = ['footnotes', 'endnotes'] as const;
export type NoteParts = Pick<DocumentModel, (typeof NOTE_KINDS)[number]>;

export const isNote = (value: unknown): value is Note =>
	typeof (value as Note | null)?.id === 'string' &&
	Array.isArray((value as Note).blocks) &&
	(value as Note).blocks.every((block) => isBlock(block));

/** The value of a JSON text, undefined for anything else. */
export function parseJson(text: unknown): unknown {
	if (typeof text !== 'string') return undefined;
	try {
		return JSON.parse(text);
	} catch {
		return undefined;
	}
}

export function parseNoteParts(text: unknown): NoteParts {
	const lists = parseJson(text) as Record<string, unknown> | null | undefined;
	const parts: NoteParts = {};
	for (const kind of NOTE_KINDS) {
		const notes = lists?.[kind];
		if (Array.isArray(notes))
			parts[kind] = notes
				.filter(isNote)
				.map((note) => ({ ...note, blocks: checkedBlocks(note.blocks) }));
	}
	return parts;
}
