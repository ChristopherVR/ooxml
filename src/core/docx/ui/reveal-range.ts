// Where a field, a content control or a paragraph a host names sits in the editor document, for
// `reveal()` and the decorations. DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { everyControlSpan } from './content-control-spans';
import { inlineRunProperties } from './inline-run-properties';

/**
 * What a host asks the editor to bring into view: a field by its identity
 * (`TextRun.fieldInstanceId`, simple or complex: a complex field from its `begin` to its `end`),
 * a content control by its id or its tag (the first with it), or a paragraph by its id (its text).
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
	const spans = everyControlSpan(doc).sort((a, b) => a.from - b.from);
	const span = spans.find((candidate) =>
		'contentControlId' in target
			? candidate.control.id === target.contentControlId
			: candidate.control.tag === target.contentControlTag,
	);
	if (!span) return undefined;
	// A block control around a table is listed as its paragraphs before the table, the table and its
	// paragraphs after it: the spans of its id that follow on from one another are the one control.
	let to = span.to;
	for (const next of spans)
		if (next.from === to && next.level === 'block' && next.control.id === span.control.id)
			to = next.to;
	return { from: span.from, to };
}
