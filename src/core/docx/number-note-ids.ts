// The note ids a file may have. A file or host may bring larger ones, and an id that two people
// picked at once, or a copied reference, leaves two references to one note. Word 16 was measured to call a file corrupt
// for a note id above 32767 and for two references to one note, so a save gives such notes ids and
// copies of their own.
import { mapStoryBlocks } from './cell-blocks';
import type { DocumentModel, Note, TextRun } from './model';
import { withRenumberedRuns } from './text-anchors';

type Reference = NonNullable<TextRun['noteReference']>;

/** The largest note id Word accepts. */
export const MAX_NOTE_ID = 32767;
const KEYS = { footnote: 'footnotes', endnote: 'endnotes' } as const;
const writable = (id: string) => /^\d{1,5}$/.test(id) && Number(id) <= MAX_NOTE_ID;

/** `model` with note ids Word accepts; the model itself when they all are. */
export function numberNoteIds(model: DocumentModel, base?: DocumentModel): DocumentModel {
	let result = model;
	for (const kind of ['footnote', 'endnote'] as const) {
		const key = KEYS[kind];
		const notes = model[key];
		if (!notes?.length) continue;
		const references: string[] = [];
		const eachReference = (visit: (reference: Reference) => Reference) =>
			mapStoryBlocks(result.blocks, (paragraph) => {
				let changed = false;
				const runs = paragraph.runs.map((run) => {
					if (run.noteReference?.kind !== kind) return run;
					const next = visit(run.noteReference);
					if (next === run.noteReference) return run;
					changed = true;
					return { ...run, noteReference: next };
				});
				return changed ? withRenumberedRuns(paragraph, runs) : paragraph;
			});
		eachReference((reference) => (references.push(reference.id), reference));
		if (references.length === new Set(references).size && notes.every((note) => writable(note.id)))
			continue;
		const separators = kind === 'footnote' ? Object.values(model.footnoteSeparators ?? {}) : [];
		const taken = new Set(
			[...notes, ...(base?.[key] ?? []), ...separators].flatMap((note) => (note ? [note.id] : [])),
		);
		// 1 is the continuation separator in some files.
		let next = 2;
		const free = () => {
			while (taken.has(String(next))) next++;
			if (next > MAX_NOTE_ID) throw new Error(`The document has more than ${MAX_NOTE_ID} ${key}.`);
			return String(next++);
		};
		const renamed = new Map<string, string>();
		const copies: Note[] = [];
		const numbered = notes.map((note) => {
			if (writable(note.id)) return note;
			const id = free();
			renamed.set(note.id, id);
			return { ...note, id };
		});
		const byId = new Map(numbered.map((note) => [note.id, note]));
		const met = new Set<string>();
		const blocks = eachReference((reference) => {
			let id = renamed.get(reference.id) ?? reference.id;
			const note = byId.get(id);
			if (note && met.has(id)) {
				id = free();
				const own = (block: string) => `${block}-${id}`;
				copies.push({
					...note,
					id,
					blocks: mapStoryBlocks(note.blocks, (p) => ({ ...p, id: own(p.id) }), own),
				});
			}
			met.add(id);
			return id === reference.id ? reference : { ...reference, id };
		});
		result = { ...result, blocks, [key]: [...numbered, ...copies] };
	}
	return result;
}
