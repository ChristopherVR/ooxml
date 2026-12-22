// Where the Accessibility pane's findings are in the editor: the core names paragraphs, tables and
// objects by id, the editor selects them by position.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, TextSelection, type Selection } from 'prosemirror-state';
import type { AccessibilityIssue } from 'ooxml-core/docx';
import { controlSpans } from 'ooxml-core/docx/ui';

function paragraphAt(doc: ProseMirrorNode, id: string) {
	let found: { node: ProseMirrorNode; pos: number } | undefined;
	doc.descendants((node, pos) => {
		if (found) return false;
		if (node.type.name === 'paragraph' && node.attrs.id === id) found = { node, pos };
		return !found && !node.isTextblock;
	});
	return found;
}

/** The selection that shows a finding, or undefined when the document no longer has its place. */
export function accessibilitySelection(
	doc: ProseMirrorNode,
	{ location }: AccessibilityIssue,
): Selection | undefined {
	if (location.kind === 'document') return undefined;
	const place = paragraphAt(doc, location.paragraphId);
	if (!place) return undefined;
	const { node, pos } = place;
	const start = pos + 1;
	if (location.kind === 'drawing') {
		let index = 0;
		let at: number | undefined;
		node.descendants((child, offset) => {
			if (child.type.name === 'image' && index++ === location.index) at = start + offset;
			return at === undefined;
		});
		return at === undefined ? undefined : NodeSelection.create(doc, at);
	}
	if (location.kind === 'control') {
		const span = controlSpans(doc).find((item) => item.control.id === location.controlId);
		// Just inside the control, where Properties opens for it.
		return TextSelection.near(doc.resolve(span ? Math.min(span.from + 1, span.to) : start));
	}
	if (location.kind === 'text') {
		// Inline objects take one position each, as the stand-in character does.
		const offset = node
			.textBetween(0, node.content.size, undefined, '\ufffc')
			.indexOf(location.text);
		if (offset >= 0)
			return TextSelection.create(doc, start + offset, start + offset + location.text.length);
		return TextSelection.create(doc, start, start + node.content.size);
	}
	return TextSelection.near(doc.resolve(start));
}
