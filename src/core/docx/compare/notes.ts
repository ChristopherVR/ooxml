import { documentBlockLists, mapDocumentParagraphs } from '../document-paragraphs';
import type { Block, DocumentModel, Note, Paragraph, TextRun } from '../model';
import type { CompareContext } from './context';
import { compareStory } from './story';

type Ref = NonNullable<TextRun['noteReference']>;
type Kind = Ref['kind'];
const NOTE_KEYS = { footnote: 'footnotes', endnote: 'endnotes' } as const;
const KINDS = ['footnote', 'endnote'] as const;
const referenceKey = (ref: Ref) => ref.kind + ':' + ref.id;

function paragraphs(blocks: Block[]): Paragraph[] {
	return blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
	);
}

function anchors(blocks: Block[]) {
	const matches = new Map<string, { text: string; refs: Ref[] }>();
	const occurrences = new Map<string, number>();
	for (const paragraph of paragraphs(blocks)) {
		const text = paragraph.runs.map((run) => (run.noteReference ? '' : run.text)).join('');
		if (!text.trim()) continue;
		occurrences.set(text, (occurrences.get(text) ?? 0) + 1);
		let offset = 0;
		for (const run of paragraph.runs) {
			if (!run.noteReference) {
				offset += run.text.length;
				continue;
			}
			const ref = run.noteReference;
			const anchor = JSON.stringify([text, offset, ref.kind, ref.customMark]);
			const at = matches.get(anchor);
			if (at) at.refs.push(ref);
			else matches.set(anchor, { text, refs: [ref] });
		}
	}
	return new Map(
		[...matches].flatMap(([anchor, match]) =>
			occurrences.get(match.text) === 1 ? [[anchor, match.refs] as const] : [],
		),
	);
}

interface NoteStory {
	original: Note | undefined;
	revised: Note | undefined;
	id: string;
	kind: Kind;
}

/**
 * A note identifier is package-local. Pair only unique references to the same unchanged text
 * position; as with other unpaired content, preserve uncertain matches as deletions/insertions.
 */
export function prepareNoteComparison(original: DocumentModel, revised: DocumentModel) {
	const references = (model: DocumentModel) =>
		documentBlockLists(model)
			.flatMap(paragraphs)
			.flatMap((p) => p.runs.flatMap((r) => (r.noteReference ? [r.noteReference] : [])));
	const beforeReferences = references(original);
	const afterReferences = references(revised);
	const originalAnchors =
		beforeReferences.length && afterReferences.length
			? anchors(original.blocks)
			: new Map<string, Ref[]>();
	const revisedAnchors = originalAnchors.size ? anchors(revised.blocks) : new Map<string, Ref[]>();
	const refIds = new Map<string, string>();
	const originalRefs = new Map<string, number>();
	const revisedRefs = new Map<string, number>();
	for (const [refs, counts] of [
		[beforeReferences, originalRefs],
		[afterReferences, revisedRefs],
	] as const)
		for (const ref of refs) {
			const key = referenceKey(ref);
			counts.set(key, (counts.get(key) ?? 0) + 1);
		}
	const old = (kind: Kind) =>
		new Map((original[NOTE_KEYS[kind]] ?? []).map((note) => [note.id, note]));
	const updated = (kind: Kind) =>
		new Map((revised[NOTE_KEYS[kind]] ?? []).map((note) => [note.id, note]));
	const originals = { footnote: old('footnote'), endnote: old('endnote') };
	const revisions = { footnote: updated('footnote'), endnote: updated('endnote') };
	const stories = new Map<string, NoteStory>();
	let partial = false;
	for (const [anchor, from] of originalAnchors) {
		const to = revisedAnchors.get(anchor);
		const a = from[0];
		const b = to?.[0];
		if (
			from.length !== 1 ||
			to?.length !== 1 ||
			!a ||
			!b ||
			originalRefs.get(referenceKey(a)) !== 1 ||
			revisedRefs.get(referenceKey(b)) !== 1
		)
			continue;
		const oldNote = originals[a.kind].get(a.id);
		const newNote = revisions[b.kind].get(b.id);
		if (!oldNote || !newNote) continue;
		refIds.set(referenceKey(a), b.id);
		stories.set(referenceKey(b), { original: oldNote, revised: newNote, id: b.id, kind: b.kind });
	}
	const occupied = {
		footnote: new Set(revisions.footnote.keys()),
		endnote: new Set(revisions.endnote.keys()),
	};
	for (const ref of afterReferences) occupied[ref.kind].add(ref.id);
	const next = { footnote: 1, endnote: 1 };
	for (const ref of beforeReferences) {
		const key = referenceKey(ref);
		if (refIds.has(key)) continue;
		const note = originals[ref.kind].get(ref.id);
		const numbers = occupied[ref.kind];
		while (numbers.has(String(next[ref.kind]))) next[ref.kind]++;
		const id = String(next[ref.kind]++);
		numbers.add(id);
		refIds.set(key, id);
		if (note)
			stories.set(referenceKey({ ...ref, id }), {
				original: note,
				revised: undefined,
				id,
				kind: ref.kind,
			});
		else partial = true;
	}
	for (const ref of afterReferences) {
		const key = referenceKey(ref);
		const note = revisions[ref.kind].get(ref.id);
		if (!note) partial = true;
		else if (!stories.has(key))
			stories.set(key, { original: undefined, revised: note, id: ref.id, kind: ref.kind });
	}
	const normalized = refIds.size
		? mapDocumentParagraphs(original, (paragraph) => ({
				...paragraph,
				runs: paragraph.runs.map((run) => {
					const ref = run.noteReference;
					const id = ref && refIds.get(referenceKey(ref));
					return ref && id ? { ...run, noteReference: { ...ref, id } } : run;
				}),
			}))
		: original;
	return { normalized, stories, partial };
}

export type PreparedNotes = ReturnType<typeof prepareNoteComparison>;

export function compareNotes(
	prepared: PreparedNotes,
	revised: DocumentModel,
	comparedBlocks: Block[],
	context: CompareContext,
): Pick<DocumentModel, 'footnotes' | 'endnotes'> {
	const present = new Set(
		paragraphs(comparedBlocks).flatMap((p) =>
			p.runs.flatMap((r) => (r.noteReference ? [referenceKey(r.noteReference)] : [])),
		),
	);
	const result: Pick<DocumentModel, 'footnotes' | 'endnotes'> = {};
	for (const kind of KINDS) {
		const key = NOTE_KEYS[kind];
		const next = new Map((revised[key] ?? []).map((note) => [note.id, note]));
		for (const [id, story] of prepared.stories) {
			if (story.kind !== kind || !present.has(id)) continue;
			const before = story.original?.blocks ?? [
				{ type: 'paragraph' as const, id: context.blockId(), runs: [] },
			];
			const after = story.revised?.blocks ?? [
				{ type: 'paragraph' as const, id: context.blockId(), runs: [] },
			];
			next.set(story.id, { id: story.id, blocks: compareStory(before, after, context) });
		}
		if (next.size || revised[key]) result[key] = [...next.values()];
	}
	if (prepared.partial) {
		context.omitted.add('notes');
		context.warn('Some footnote or endnote references have no corresponding note to compare.');
	}
	return result;
}
