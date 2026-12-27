import type { DocumentModel, Note } from './model';

const KEYS = { footnote: 'footnotes', endnote: 'endnotes' } as const;

function referenced(xml: string, kind: keyof typeof KEYS): Set<string> {
	const reference = new RegExp(`<[^\\s<>/]*:${kind}Reference\\s[^<>]*`, 'g');
	const ids = new Set<string>();
	for (const [tag] of xml.matchAll(reference)) {
		const id = /:id\s*=\s*["']([^"']*)/.exec(tag)?.[1];
		if (id !== undefined) ids.add(id);
	}
	return ids;
}

/** Whether the note shows a picture, shape or chart, also in a table of its own. */
const hasDrawing = (note: Note) => JSON.stringify(note.blocks).includes('"image":{');

/**
 * `model` without the notes with a picture that nothing refers to any more: Word drops a note with
 * its reference, and it does not open a file that kept such a one. A note the source file already
 * had without a reference stays. `written` and `source` are the document parts after and before
 * the save.
 */
export function withoutLostNotes(
	model: DocumentModel,
	base: DocumentModel | undefined,
	written: string,
	source: string | undefined,
): DocumentModel {
	let result = model;
	for (const kind of ['footnote', 'endnote'] as const) {
		const key = KEYS[kind];
		const drawn = (model[key] ?? []).filter(hasDrawing);
		if (!drawn.length) continue;
		const kept = referenced(written, kind);
		const before = new Set(base?.[key]?.map((note) => note.id));
		const had = source === undefined ? undefined : referenced(source, kind);
		const lost = new Set(
			drawn.filter(({ id }) => !kept.has(id) && (!before.has(id) || had?.has(id))),
		);
		if (lost.size) result = { ...result, [key]: model[key]!.filter((note) => !lost.has(note)) };
	}
	return result;
}
