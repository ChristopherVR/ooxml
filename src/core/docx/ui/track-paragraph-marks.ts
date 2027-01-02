import type { Node } from 'prosemirror-model';
import type { Transform } from 'prosemirror-transform';
import { parseLayout } from './section-part-data';
import { jsonOf } from './json-values';

interface MarkAuthor {
	author: string;
	date: string;
	nextId: (kind: string) => string;
}

/**
 * A paragraph whose mark can be tracked: it supports mark revisions and a paragraph follows it, or,
 * `beforeTable`, a table. Word marks the break that puts an inserted table into a paragraph.
 */
function trackableMark(doc: Node, node: Node, pos: number, beforeTable = false): boolean {
	if (node.type.name !== 'paragraph' || !node.type.spec.attrs?.markRevision) return false;
	const next = doc.resolve(pos + node.nodeSize).nodeAfter?.type;
	return next === node.type || (beforeTable && next?.name === 'table');
}

/** Whether a section ends with the paragraph `node`. */
export function endsSection(doc: Node, node: Node): boolean {
	return Boolean(
		parseLayout(doc.attrs.sections)?.some((section) => section.endsAtBlockId === node.attrs.id),
	);
}

/** Positions of the paragraphs whose marks (closing tokens) lie inside `from`..`to`. */
export function paragraphMarksWithin(
	doc: Node,
	from: number,
	to: number,
	beforeTable = false,
): number[] {
	const positions: number[] = [];
	doc.nodesBetween(from, to, (node, pos) => {
		if (node.isInline) return false;
		const end = pos + node.nodeSize;
		if (from <= end - 1 && end <= to && trackableMark(doc, node, pos, beforeTable))
			positions.push(pos);
		return node.type.name !== 'paragraph';
	});
	return positions;
}

function revision({ author, date, nextId }: MarkAuthor, kind: 'insert' | 'delete') {
	return { author, date, dateUtc: date, id: nextId('revision'), kind };
}

/**
 * Records the deletion of the paragraph marks at `positions` (paragraph starts in the current
 * document), as Word does when a selection spanning paragraphs is deleted or replaced. A mark the
 * author inserted and has not resolved is removed outright, joining the two paragraphs.
 */
export function trackDeletedParagraphMarks(
	transform: Transform,
	positions: readonly number[],
	who: MarkAuthor,
): void {
	for (const pos of [...positions].sort((a, b) => b - a)) {
		const node = transform.doc.nodeAt(pos);
		if (!node || !trackableMark(transform.doc, node, pos) || endsSection(transform.doc, node))
			continue;
		const pending = node.attrs.markRevision as
			| { kind?: string; author?: string; id?: string }
			| null
			| undefined;
		if (pending?.kind === 'delete') continue;
		if (pending?.kind === 'insert' && pending.author === who.author) {
			const next = transform.doc.nodeAt(pos + node.nodeSize);
			if (!next) continue;
			transform.join(pos + node.nodeSize);
			// The joined paragraph ends with the following mark, which keeps its own formatting.
			transform.setNodeMarkup(pos, undefined, { ...next.attrs });
			continue;
		}
		transform.setNodeMarkup(pos, undefined, {
			...node.attrs,
			markRevision: revision(who, 'delete'),
			...(pending?.kind === 'insert' && node.type.spec.attrs?.markInsertion
				? { markInsertion: pending }
				: {}),
		});
	}
}

/**
 * Records the paragraph marks that content inserted at `from`..`to` brought in (pasted paragraphs,
 * Enter over a selection). When the insertion split a paragraph, its last part ends with the
 * paragraph's original mark, so it keeps the original formatting and identity and rejecting the
 * inserted marks restores the paragraph.
 */
export function trackInsertedParagraphMarks(
	transform: Transform,
	from: number,
	to: number,
	original: Node | undefined,
	who: MarkAuthor,
): void {
	const doc = transform.doc;
	// A pasted paragraph keeps a mark revision it carries; the split paragraph's copy is replaced.
	const originalMark = jsonOf(original?.attrs.markRevision ?? null);
	const inserted = paragraphMarksWithin(doc, from, to, true).filter((pos) => {
		const mark = doc.nodeAt(pos)?.attrs.markRevision;
		return !mark || jsonOf(mark) === originalMark;
	});
	if (!inserted.length) return;
	const $to = doc.resolve(to);
	const tail = $to.depth ? $to.before() : -1;
	const restoreTail =
		original?.type === $to.parent.type && tail >= from && !inserted.includes(tail);
	// Paragraph-level bookmarks cannot be safely assigned to two split fragments, except around a
	// table: its rows are tracked, and rejecting them has to join the paragraph again.
	const dividedByTable = () =>
		inserted.some((pos) => {
			const node = expectNode(doc, pos);
			return doc.resolve(pos + node.nodeSize).nodeAfter?.type.name === 'table';
		});
	if (restoreTail && original?.attrs.bookmarks?.length && !dividedByTable()) return;
	const used = new Set<string>();
	doc.descendants((node, pos) => {
		if (node.attrs.id && !inserted.includes(pos)) used.add(String(node.attrs.id));
		return !node.isTextblock;
	});
	if (restoreTail && original?.attrs.id) used.add(String(original.attrs.id));
	if (restoreTail) transform.setNodeMarkup(tail, undefined, { ...original?.attrs });
	else trackClosedInsertionAtEnd(transform, from, to, used, who);
	for (const pos of inserted) {
		const node = expectNode(transform.doc, pos);
		let id = String(node.attrs.id ?? '');
		while (!id || used.has(id)) id = who.nextId('paragraph');
		used.add(id);
		transform.setNodeMarkup(pos, undefined, {
			...node.attrs,
			id,
			markRevision: revision(who, 'insert'),
		});
	}
}

/**
 * Whole paragraphs inserted after the last paragraph of the body or a cell: the last one has no
 * paragraph after it, so its mark cannot be recorded. As when Word inserts paragraphs before the
 * final mark, the paragraph before them ends with the inserted mark instead (a fresh id) and the
 * last inserted paragraph ends with that paragraph's original mark, attributes and identity, so
 * rejecting the inserted marks gives the original paragraph back without an empty one after it.
 */
function trackClosedInsertionAtEnd(
	transform: Transform,
	from: number,
	to: number,
	used: Set<string>,
	who: MarkAuthor,
): void {
	const doc = transform.doc;
	const $from = doc.resolve(from);
	const $to = doc.resolve(to);
	const previous = $from.nodeBefore;
	const last = $to.nodeBefore;
	if (
		!previous ||
		!last ||
		$to.nodeAfter ||
		$from.depth !== $to.depth ||
		previous.type.name !== 'paragraph' ||
		last.type !== previous.type ||
		!previous.type.spec.attrs?.markRevision ||
		previous.attrs.markRevision ||
		last.attrs.markRevision ||
		// Paragraph-level bookmarks cannot be safely moved to another paragraph.
		previous.attrs.bookmarks?.length
	)
		return;
	const previousPos = from - previous.nodeSize;
	let id = '';
	while (!id || used.has(id)) id = who.nextId('paragraph');
	used.add(id);
	transform.setNodeMarkup(to - last.nodeSize, undefined, { ...previous.attrs });
	transform.setNodeMarkup(previousPos, undefined, {
		...previous.attrs,
		id,
		markRevision: revision(who, 'insert'),
	});
}

function expectNode(doc: Node, pos: number): Node {
	const node = doc.nodeAt(pos);
	if (!node) throw new Error(`No paragraph at ${pos}.`);
	return node;
}
