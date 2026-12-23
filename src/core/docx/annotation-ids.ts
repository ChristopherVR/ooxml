// Annotation `w:id`s (bookmarks, move ranges) for one package part. A save writes a part with
// several allocators (one per applyBlocks call, nested text box stories included, plus the text
// box fallback sync), so they share one counter per document: no two hand out the same id,
// whatever order the writes run in.
import type { Block, Paragraph } from './model';
import { getW, WORD_NS, type XmlDocument } from './xml';

interface PartIds {
	/** The next id to hand out; every allocator of the document draws from it. */
	next: number;
	/** The largest ids the allocators' models reserve, read at the first allocation after each. */
	pending: (() => number)[];
}

const parts = new WeakMap<XmlDocument, PartIds>();

function idsOf(doc: XmlDocument): PartIds {
	let part = parts.get(doc);
	if (!part) parts.set(doc, (part = { next: 0, pending: [] }));
	return part;
}

/** The largest id in `doc`. */
function writtenMax(doc: XmlDocument): number {
	let max = -1;
	for (const element of Array.from(doc.getElementsByTagNameNS(WORD_NS, '*')))
		max = Math.max(max, asId(getW(element, 'id')));
	return max;
}

/**
 * Keeps the ids now in `doc` from being handed out, for a writer that is about to take some of its
 * markup out: a text box is written while the paragraph around it is in pieces.
 */
export function reserveAnnotationIds(doc: XmlDocument): void {
	const part = idsOf(doc);
	part.next = Math.max(part.next, writtenMax(doc) + 1);
}

export function forEachParagraph(blocks: Block[], visit: (paragraph: Paragraph) => void): void {
	for (const block of blocks)
		if (block.type === 'paragraph') visit(block);
		else for (const row of block.rows) for (const cell of row) cell.paragraphs.forEach(visit);
}

function asId(id: string | undefined): number {
	const value = Number(id);
	return id && Number.isSafeInteger(value) ? value : -1;
}

/** The largest revision id among `blocks`, which may not be written into the part yet. */
function revisionMax(blocks: Block[]): number {
	let max = -1;
	forEachParagraph(blocks, (paragraph) => {
		max = Math.max(max, asId(paragraph.markRevision?.id), asId(paragraph.markInsertion?.id));
		for (const run of paragraph.runs)
			max = Math.max(max, asId(run.revision?.id), asId(run.insertion?.id));
	});
	return max;
}

/**
 * Hands out annotation `w:id`s after the largest id already in the part, among the model's
 * revisions, or handed out by another allocator of the same document, so new markers never
 * collide with existing ones or with each other.
 */
export function annotationIdAllocator(
	doc: XmlDocument,
	blocks: Block[],
	/** The largest id in parts of the document `doc` does not hold. */
	outsideMax = -1,
): () => string {
	const state = idsOf(doc);
	state.pending.push(() => Math.max(outsideMax, revisionMax(blocks)));
	let scanned = false;
	return () => {
		let max = -1;
		if (!scanned) {
			// The part may have gained ids no allocator handed out (copied or rewritten markup).
			max = writtenMax(doc);
			scanned = true;
		}
		for (const reserve of state.pending.splice(0)) max = Math.max(max, reserve());
		state.next = Math.max(state.next, max + 1);
		return String(state.next++);
	};
}
