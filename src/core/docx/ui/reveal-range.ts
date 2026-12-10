// Where a field or a content control a host names sits in the editor document, for `reveal()`.
// DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { everyControlSpan } from './content-control-spans';
import { inlineRunProperties } from './inline-run-properties';

/**
 * What a host asks the editor to bring into view: a field by its identity
 * (`TextRun.fieldInstanceId`, simple or complex: a complex field from its `begin` to its `end`),
 * or a content control by its id or its tag (the first with it).
 */
export type DocxRevealTarget =
	| { fieldInstanceId: string }
	| { contentControlId: string }
	| { contentControlTag: string };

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
			// A complex field's markers keep their run properties in their `format` attribute.
			const identity =
				props?.fieldInstanceId ??
				(!node.isText && node.attrs.format ? inlineRunProperties(node).fieldInstanceId : undefined);
			if (identity === target.fieldInstanceId)
				range = { from: range?.from ?? pos, to: pos + node.nodeSize };
			return false;
		});
		return range;
	}
	const span = everyControlSpan(doc).find((candidate) =>
		'contentControlId' in target
			? candidate.control.id === target.contentControlId
			: candidate.control.tag === target.contentControlTag,
	);
	return span && { from: span.from, to: span.to };
}
