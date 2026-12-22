import { documentBlockLists, mapDocumentParagraphs } from '../document-paragraphs';
import type { Block, DocumentModel, Note, Paragraph, Table, TextRun } from '../model';
import { carriedStory } from './combine/story';
import type { CompareContext } from './context';
import { compareWholeStory } from './story';
import { matchesRowsInPlace } from './table';
import { isAtomicRun } from './tokens';
import type { CompareGranularity } from './types';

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

interface OrdinaryAnchor {
	ref: Ref;
	left: string;
	right: string;
}

function plainParagraph(block: Block): block is Paragraph {
	return (
		block.type === 'paragraph' &&
		!block.bookmarks?.length &&
		!block.bookmarkAnchors?.anchors.length &&
		!block.contentControl
	);
}

function plainTextRun(run: TextRun): boolean {
	return (
		!isAtomicRun(run) &&
		!run.field &&
		!run.link &&
		!run.commentIds?.length &&
		!run.contentControl &&
		!run.outerContentControls?.length
	);
}

function ordinaryAnchor(block: Block): OrdinaryAnchor | undefined {
	if (!plainParagraph(block)) return undefined;
	let ref: Ref | undefined;
	let left = '';
	let right = '';
	for (const run of block.runs) {
		if (run.noteReference) {
			if (ref || run.noteReference.customMark) return undefined;
			ref = run.noteReference;
		} else {
			if (!plainTextRun(run)) return undefined;
			if (ref) right += run.text;
			else left += run.text;
		}
	}
	return ref ? { ref, left, right } : undefined;
}

function plainNote(note: Note): boolean {
	return note.blocks.every(
		(block) =>
			plainParagraph(block) && block.runs.every((run) => run.noteMark || plainTextRun(run)),
	);
}

function flankCounts(anchors: readonly (OrdinaryAnchor | undefined)[], side: 'left' | 'right') {
	const counts = new Map<string, number>();
	for (const anchor of anchors) {
		if (!anchor) continue;
		const text = anchor[side];
		counts.set(text, (counts.get(text) ?? 0) + 1);
	}
	return counts;
}

function rectangularCellAnchors(table: Table): (OrdinaryAnchor | undefined)[] | undefined {
	const columns = table.rows[0]?.length;
	if (!columns || table.contentControl || table.outerContentControls?.length) return undefined;
	const anchors: (OrdinaryAnchor | undefined)[] = [];
	for (const [rowIndex, row] of table.rows.entries()) {
		const rowProperties = table.rowProperties?.[rowIndex];
		if (row.length !== columns || rowProperties?.gridBefore || rowProperties?.gridAfter)
			return undefined;
		for (const cell of row) {
			if (
				(cell.gridSpan ?? 1) !== 1 ||
				cell.verticalMerge ||
				cell.contentControl ||
				cell.nestedTables?.length ||
				cell.sourceBlocks ||
				cell.paragraphs.length !== 1
			)
				return undefined;
			const paragraph = cell.paragraphs[0]!;
			const anchor = ordinaryAnchor(paragraph);
			if (!anchor && paragraph.runs.some((run) => run.noteReference)) return undefined;
			anchors.push(anchor);
		}
	}
	return anchors;
}

function uniqueFlankMatcher(
	from: readonly (OrdinaryAnchor | undefined)[],
	to: readonly (OrdinaryAnchor | undefined)[],
) {
	const leftBefore = flankCounts(from, 'left');
	const leftAfter = flankCounts(to, 'left');
	const rightBefore = flankCounts(from, 'right');
	const rightAfter = flankCounts(to, 'right');
	const unique = (text: string, a: Map<string, number>, b: Map<string, number>): boolean =>
		a.get(text) === 1 &&
		b.get(text) === 1 &&
		(text.match(/[\p{L}\p{N}][\p{L}\p{M}\p{N}]*/gu)?.length ?? 0) >= 2;
	return (a?: OrdinaryAnchor, b?: OrdinaryAnchor): Array<[Ref, Ref]> => {
		if (!a || !b || a.ref.kind !== b.ref.kind) return [];
		if (a.left === b.left && a.right === b.right) return [];
		return (a.left === b.left && unique(a.left, leftBefore, leftAfter)) ||
			(a.right === b.right && unique(a.right, rightBefore, rightAfter))
			? [[a.ref, b.ref]]
			: [];
	};
}

type PlainBodyRow = { kind: 'text'; text: string } | { kind: 'note'; anchor: OrdinaryAnchor };

function plainBodyRows(blocks: Block[]) {
	const rows: PlainBodyRow[] = [];
	const counts = new Map<string, number>();
	const notes: OrdinaryAnchor[] = [];
	for (const block of blocks) {
		if (!plainParagraph(block) || block.sourceParagraphPropertiesXml?.includes(':sectPr'))
			return undefined;
		const anchor = ordinaryAnchor(block);
		if (anchor) {
			rows.push({ kind: 'note', anchor });
			notes.push(anchor);
		} else {
			if (!block.runs.every(plainTextRun)) return undefined;
			const text = block.runs.map((run) => run.text).join('');
			if (!text.trim()) continue;
			rows.push({ kind: 'text', text });
			counts.set(text, (counts.get(text) ?? 0) + 1);
		}
	}
	return { rows, counts, notes };
}

function bracketedAnchors(rows: PlainBodyRow[], stable: ReadonlySet<string>) {
	const boundaries: string[] = [];
	const gaps: OrdinaryAnchor[][] = [];
	let pending: OrdinaryAnchor[] = [];
	for (const row of rows) {
		if (row.kind === 'note') {
			pending.push(row.anchor);
		} else if (stable.has(row.text)) {
			if (boundaries.length) gaps.push(pending);
			boundaries.push(row.text);
			pending = [];
		}
	}
	return { boundaries, gaps };
}

/** Separate paragraph insertions or deletions may shift a note without moving it to another passage. */
function shiftedAnchorPairs(original: Block[], revised: Block[]): Array<[Ref, Ref]> {
	const from = plainBodyRows(original);
	const to = plainBodyRows(revised);
	if (!from?.notes.length || !to?.notes.length) return [];
	const stable = new Set<string>();
	for (const [text, count] of from.counts)
		if (count === 1 && to.counts.get(text) === 1) stable.add(text);
	if (stable.size < 2) return [];
	const before = bracketedAnchors(from.rows, stable);
	const after = bracketedAnchors(to.rows, stable);
	if (before.boundaries.some((text, index) => text !== after.boundaries[index])) return [];
	const match = uniqueFlankMatcher(from.notes, to.notes);
	return before.gaps.flatMap((anchors, index) => {
		const counterparts = after.gaps[index];
		if (anchors.length !== counterparts?.length) return [];
		// Pair the entire gap in order only when every reference has its own unique flank.
		const pairs = anchors.flatMap((anchor, offset) => match(anchor, counterparts[offset]));
		return pairs.length === anchors.length ? pairs : [];
	});
}

/** An edited paragraph can keep its single note when a whole, unique flank stays anchored. */
function editedAnchorPairs(
	original: Block[],
	revised: Block[],
	granularity: CompareGranularity,
	exactIds: ReadonlyMap<string, string>,
): Array<[Ref, Ref]> {
	if (original.length !== revised.length) return [];
	if (original.some((block, index) => block.type !== revised[index]?.type)) return [];
	const from: (OrdinaryAnchor | undefined)[] = [];
	const to: (OrdinaryAnchor | undefined)[] = [];
	const singleTable = original.filter((block) => block.type === 'table').length === 1;
	for (const [index, block] of original.entries()) {
		const other = revised[index]!;
		if (block.type === 'paragraph' && other.type === 'paragraph') {
			from.push(ordinaryAnchor(block));
			to.push(ordinaryAnchor(other));
		} else if (singleTable && block.type === 'table' && other.type === 'table') {
			const a = rectangularCellAnchors(block);
			const b = rectangularCellAnchors(other);
			if (
				a?.some(Boolean) &&
				b?.some(Boolean) &&
				a.every((anchor, cellIndex) => {
					const id = anchor && exactIds.get(referenceKey(anchor.ref));
					const revisedNote = b[cellIndex]?.ref;
					return !id || (revisedNote?.kind === anchor?.ref.kind && revisedNote?.id === id);
				}) &&
				matchesRowsInPlace(block, other, granularity)
			) {
				for (const [cellIndex, anchor] of a.entries()) {
					from.push(anchor);
					to.push(b[cellIndex]);
				}
			}
		}
	}
	const match = uniqueFlankMatcher(from, to);
	return from.flatMap((anchor, index) => match(anchor, to[index]));
}

interface NoteStory {
	original: Note | undefined;
	revised: Note | undefined;
	id: string;
	kind: Kind;
}

/**
 * A note identifier is package-local. Pair only unique references to the same unchanged text
 * position, or through an unchanged flank in a comparable edited paragraph. Preserve uncertain
 * matches as deletions/insertions.
 */
export function prepareNoteComparison(
	original: DocumentModel,
	revised: DocumentModel,
	granularity: CompareGranularity,
	/** The bodies to pair notes by, when the documents' own hold tracked changes (a combination). */
	bodies: { original: Block[]; revised: Block[] } = {
		original: original.blocks,
		revised: revised.blocks,
	},
) {
	const references = (model: DocumentModel) =>
		documentBlockLists(model)
			.flatMap(paragraphs)
			.flatMap((p) => p.runs.flatMap((r) => (r.noteReference ? [r.noteReference] : [])));
	const beforeReferences = references(original);
	const afterReferences = references(revised);
	const originalAnchors =
		beforeReferences.length && afterReferences.length
			? anchors(bodies.original)
			: new Map<string, Ref[]>();
	const revisedAnchors = originalAnchors.size ? anchors(bodies.revised) : new Map<string, Ref[]>();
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
	// A reference without a note is compared as one to an empty note, which is how Word repairs it.
	for (const [notes, refs, side] of [
		[originals, beforeReferences, 'a'],
		[revisions, afterReferences, 'b'],
	] as const)
		for (const ref of refs)
			if (!notes[ref.kind].has(ref.id))
				notes[ref.kind].set(ref.id, {
					id: ref.id,
					blocks: [{ type: 'paragraph', id: `compare-${side}-${ref.kind}-${ref.id}`, runs: [] }],
				});
	const stories = new Map<string, NoteStory>();
	const pair = (a: Ref, b: Ref, plainOnly = false): void => {
		const originalKey = referenceKey(a);
		const revisedKey = referenceKey(b);
		if (
			refIds.has(originalKey) ||
			stories.has(revisedKey) ||
			originalRefs.get(originalKey) !== 1 ||
			revisedRefs.get(revisedKey) !== 1
		)
			return;
		const oldNote = originals[a.kind].get(a.id);
		const newNote = revisions[b.kind].get(b.id);
		if (!oldNote || !newNote || (plainOnly && (!plainNote(oldNote) || !plainNote(newNote)))) return;
		refIds.set(originalKey, b.id);
		stories.set(revisedKey, { original: oldNote, revised: newNote, id: b.id, kind: b.kind });
	};
	for (const [anchor, from] of originalAnchors) {
		const to = revisedAnchors.get(anchor);
		if (from.length !== 1 || to?.length !== 1) continue;
		pair(from[0]!, to[0]!);
	}
	const hasUnpairedReferences = () =>
		originalRefs.size > refIds.size && revisedRefs.size > stories.size;
	if (hasUnpairedReferences())
		for (const [a, b] of editedAnchorPairs(bodies.original, bodies.revised, granularity, refIds))
			pair(a, b, true);
	// Insertions and deletions can cancel out without keeping individual paragraph positions.
	if (hasUnpairedReferences())
		for (const [a, b] of shiftedAnchorPairs(bodies.original, bodies.revised)) pair(a, b, true);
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
	}
	for (const ref of afterReferences) {
		const key = referenceKey(ref);
		const note = revisions[ref.kind].get(ref.id);
		if (note && !stories.has(key))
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
	return { normalized, stories };
}

export type PreparedNotes = ReturnType<typeof prepareNoteComparison>;

export function compareNotes(
	prepared: PreparedNotes,
	revised: DocumentModel,
	comparedBlocks: Block[],
	context: CompareContext,
	compareText = true,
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
			// Without note comparison a paired note keeps its revised text; a deleted note is still
			// shown as deleted text so rejecting its reference gives the original note back.
			if (!compareText && story.original && story.revised) continue;
			// A note only one copy has goes with its reference, which carries the tracked change.
			if (context.combine && (!story.original || !story.revised)) {
				const blocks = story.original
					? carriedStory(story.original.blocks, 'original', context)
					: (next.get(id)?.blocks ?? story.revised!.blocks);
				next.set(story.id, { id: story.id, blocks });
				continue;
			}
			const before = story.original?.blocks ?? [
				{ type: 'paragraph' as const, id: context.blockId(), runs: [] },
			];
			const after = story.revised?.blocks ?? [
				{ type: 'paragraph' as const, id: context.blockId(), runs: [] },
			];
			next.set(story.id, { id: story.id, blocks: compareWholeStory(before, after, context) });
		}
		if (next.size || revised[key]) result[key] = [...next.values()];
	}
	return result;
}
