import type { Node } from 'prosemirror-model';
import type { Transform } from 'prosemirror-transform';
import { inlineNodeRun, runToInlineNodes } from './run-adapter';
import { updatedInlineRunAttributes } from './inline-run-properties';

/** Breaks and note references, which record their revisions in their own run properties. */
const REVISED_ATOMS = new Set(['pageBreak', 'noteReference']);

/** Whether Track Changes records an insertion or deletion of `node` (text, a break or a note). */
export function isRevisedInline(node: Node): boolean {
	return (
		node.isText ||
		node.type.name === 'hardBreak' ||
		(REVISED_ATOMS.has(node.type.name) && Boolean(node.type.spec.attrs?.format))
	);
}

/**
 * Text marks on line, page and column breaks and note references must be stored as run attributes
 * before Yjs sees them.
 */
export function canonicalHardBreak(node: Node): Node {
	if (node.isText || !isRevisedInline(node) || !node.type.spec.attrs?.format || !node.marks.length)
		return node;
	const projected = runToInlineNodes(inlineNodeRun(node)!, node.type.schema)[0]!;
	return node.type.create(updatedInlineRunAttributes(node, projected.attrs.format));
}

export function canonicalizeHardBreaks(tr: Transform, from: number, to: number): void {
	const breaks: { pos: number; node: Node }[] = [];
	tr.doc.nodesBetween(from, to, (node, pos) => {
		const canonical = canonicalHardBreak(node);
		if (!node.eq(canonical)) breaks.push({ pos, node: canonical });
	});
	for (const { pos, node } of breaks) tr.setNodeMarkup(pos, undefined, node.attrs, node.marks);
}
