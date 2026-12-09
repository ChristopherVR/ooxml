import type { Node } from 'prosemirror-model';
import type { Transform } from 'prosemirror-transform';

interface MarkAuthor {
	author: string;
	date: string;
	nextId: (kind: string) => string;
}

/** A paragraph whose mark can be tracked: it supports mark revisions and a paragraph follows it. */
function trackableMark(doc: Node, node: Node, pos: number): boolean {
	if (node.type.name !== 'paragraph' || !node.type.spec.attrs?.markRevision) return false;
	return doc.resolve(pos + node.nodeSize).nodeAfter?.type === node.type;
}

function endsSection(doc: Node, node: Node): boolean {
	if (typeof doc.attrs.sections !== 'string') return false;
	try {
		const sections = JSON.parse(doc.attrs.sections) as { endsAtBlockId?: string }[];
		return sections.some((section) => section.endsAtBlockId === node.attrs.id);
	} catch {
		return true;
	}
}

/** Positions of the paragraphs whose marks (closing tokens) lie inside `from`..`to`. */
export function paragraphMarksWithin(doc: Node, from: number, to: number): number[] {
	const positions: number[] = [];
	doc.nodesBetween(from, to, (node, pos) => {
		if (node.isInline) return false;
		const end = pos + node.nodeSize;
		if (from <= end - 1 && end <= to && trackableMark(doc, node, pos)) positions.push(pos);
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
	const originalMark = JSON.stringify(original?.attrs.markRevision ?? null);
	const inserted = paragraphMarksWithin(doc, from, to).filter((pos) => {
		const mark = doc.nodeAt(pos)?.attrs.markRevision;
		return !mark || JSON.stringify(mark) === originalMark;
	});
	if (!inserted.length) return;
	const $to = doc.resolve(to);
	const tail = $to.depth ? $to.before() : -1;
	const restoreTail =
		original?.type === $to.parent.type && tail >= from && !inserted.includes(tail);
	// Paragraph-level bookmarks cannot be safely assigned to two split fragments.
	if (restoreTail && original?.attrs.bookmarks?.length) return;
	const used = new Set<string>();
	doc.descendants((node, pos) => {
		if (node.attrs.id && !inserted.includes(pos)) used.add(String(node.attrs.id));
		return !node.isTextblock;
	});
	if (restoreTail && original?.attrs.id) used.add(String(original.attrs.id));
	if (restoreTail) transform.setNodeMarkup(tail, undefined, { ...original?.attrs });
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

function expectNode(doc: Node, pos: number): Node {
	const node = doc.nodeAt(pos);
	if (!node) throw new Error(`No paragraph at ${pos}.`);
	return node;
}
