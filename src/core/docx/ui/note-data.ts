// The notes a `noteParts` attribute holds. A co-author's editor can put any text there, so whatever
// is no note is left out before anything reads its blocks.
import type { Block, DocumentModel, Note } from '../model';
import { checkedBlocks } from './story-data';

export const NOTE_KINDS = ['footnotes', 'endnotes'] as const;
export type NoteParts = Pick<DocumentModel, (typeof NOTE_KINDS)[number]>;

const each = (value: unknown, test: (item: unknown) => boolean): boolean =>
	Array.isArray(value) && value.every(test);

/** Tables in tables: more than any page has room for, and few enough to go through them all. */
const MAX_DEPTH = 100;

function isBlock(value: unknown, depth = 0): value is Block {
	const block = value as Partial<Record<'type' | 'runs' | 'rows', unknown>> | null;
	if (block?.type === 'paragraph')
		return each(block.runs, (run) => typeof (run as { text?: unknown } | null)?.text === 'string');
	return (
		block?.type === 'table' &&
		depth < MAX_DEPTH &&
		each(block.rows, (row) =>
			each(row, (cell) => {
				const { paragraphs, sourceBlocks } = (cell ?? {}) as Record<string, unknown>;
				return (
					each(paragraphs, (item) => isBlock(item, depth) && item.type === 'paragraph') &&
					(sourceBlocks === undefined || each(sourceBlocks, (item) => isBlock(item, depth + 1)))
				);
			}),
		)
	);
}

export const isNote = (value: unknown): value is Note =>
	typeof (value as Note | null)?.id === 'string' &&
	each((value as Note).blocks, (block) => isBlock(block));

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
