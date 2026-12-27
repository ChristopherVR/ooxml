import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { createDocument, type Paragraph, type Revision } from '../model';
import { resolveParagraphMark } from '../revision-commands';
import { paragraphAttrs, paragraphFromAttrs } from './paragraph-attributes';
import { parseLayout } from './section-part-data';

export function paragraphMarkRevision(node: Node): Revision | undefined {
	const revision = node.attrs.markRevision as Revision | undefined;
	return node.type.name === 'paragraph' &&
		(revision?.kind === 'insert' ||
			revision?.kind === 'delete' ||
			revision?.kind === 'moveFrom' ||
			revision?.kind === 'moveTo')
		? revision
		: undefined;
}

/** Merge model attributes with the existing editor fragments, retaining marks and object identity. */
export function resolveParagraphMarkRange(
	tr: Transaction,
	pos: number,
	mode: 'accept' | 'reject',
): void {
	const node = tr.doc.nodeAt(pos);
	if (!node) return;
	const revision = paragraphMarkRevision(node);
	if (!revision) return;
	const following = tr.doc.resolve(pos + node.nodeSize).nodeAfter;
	const keepBreak =
		(mode === 'accept') === (revision.kind === 'insert' || revision.kind === 'moveTo') ||
		// Text cannot be joined with a table: the break before one stays, and its mark goes.
		(following?.type.name === 'table' && node.content.size > 0);
	const current = paragraphFromAttrs(node.attrs, String(node.attrs.id), []);
	const nextPos = pos + node.nodeSize;
	if (
		!keepBreak &&
		parseLayout(tr.doc.attrs.sections)?.some((section) => section.endsAtBlockId === current.id)
	)
		throw new Error('Cannot resolve a paragraph mark across a section boundary.');
	// An empty paragraph before a table joins with nothing: it goes, as Word removes it.
	if (!keepBreak && following?.type.name === 'table') {
		tr.delete(pos, nextPos);
		return;
	}
	const blocks = [current];
	if (following?.type.name === 'paragraph')
		blocks.push(paragraphFromAttrs(following.attrs, String(following.attrs.id), []));
	const result = resolveParagraphMark({ ...createDocument(), blocks }, revision.id, keepBreak)
		.blocks[0] as Paragraph;
	if (keepBreak) {
		tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...paragraphAttrs(result) });
		return;
	}
	if (!following || following.type !== node.type)
		throw new Error('Cannot merge different paragraph node types.');
	// Join the two paragraphs where they meet, so the text of both keeps its positions: replacing
	// both with a merged copy read as all of their text deleted, which dropped every bookmark
	// anchored in either. The merged paragraph takes the following paragraph's properties.
	tr.join(nextPos);
	tr.setNodeMarkup(
		pos,
		undefined,
		{ ...following.attrs, ...paragraphAttrs(result) },
		following.marks,
	);
}
