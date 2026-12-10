// Where a field or a content control a host names sits in the editor document, for `reveal()`.
// DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { everyControlSpan } from './content-control-spans';

/**
 * What a host asks the editor to bring into view: a simple field by its identity
 * (`TextRun.fieldInstanceId`), a content control by its id or its tag (the first with it), or a
 * paragraph by its id (its text).
 */
export type DocxRevealTarget =
	| { fieldInstanceId: string }
	| { contentControlId: string }
	| { contentControlTag: string }
	| { paragraphId: string };

/** The document range `target` covers, or undefined when the document has none. */
export function revealRange(
	doc: ProseMirrorNode,
	target: DocxRevealTarget,
): { from: number; to: number } | undefined {
	if ('fieldInstanceId' in target) {
		let range: { from: number; to: number } | undefined;
		doc.descendants((node, pos) => {
			if (!node.isInline) return true;
			const props = node.marks.find((mark) => mark.type.name === 'runProperties')?.attrs.props as
				| { fieldInstanceId?: unknown }
				| undefined;
			if (props?.fieldInstanceId === target.fieldInstanceId)
				range = { from: range?.from ?? pos, to: pos + node.nodeSize };
			return false;
		});
		return range;
	}
	if ('paragraphId' in target) {
		let range: { from: number; to: number } | undefined;
		doc.descendants((node, pos) => {
			if (range || node.isInline) return false;
			if (node.type.name !== 'paragraph' || node.attrs.id !== target.paragraphId) return true;
			range = { from: pos + 1, to: pos + node.nodeSize - 1 };
			return false;
		});
		return range;
	}
	// A target naming none of these finds nothing, rather than the first control without a tag.
	if (!('contentControlId' in target) && !('contentControlTag' in target)) return undefined;
	const span = everyControlSpan(doc).find((candidate) =>
		'contentControlId' in target
			? candidate.control.id === target.contentControlId
			: candidate.control.tag === target.contentControlTag,
	);
	return span && { from: span.from, to: span.to };
}
