// A picture changed under Track Changes: the new copy stays selected beside the deleted one.
import { EditorState, NodeSelection } from 'prosemirror-state';
import { expect, it } from 'vitest';
import { schema } from './schema';
import { trackChangesPlugin } from './track-changes-mode';

/** The width of each picture, and of the selected one. */
function shown({ doc, selection }: EditorState) {
	const widths: number[] = [];
	doc.descendants((node) => {
		if (node.type.name === 'image') widths.push(node.attrs.widthPx);
	});
	return [widths, selection instanceof NodeSelection ? selection.node.attrs.widthPx : undefined];
}

it('keeps the changed picture selected, so the next change replaces that copy', () => {
	const image = schema.node('image', { widthPx: 10, heightPx: 10 });
	let editor = EditorState.create({
		doc: schema.node('doc', null, [schema.node('paragraph', null, [image])]),
		plugins: [
			trackChangesPlugin(
				() => 'Ada',
				() => true,
			),
		],
	});
	const widen = (widthPx: number) => {
		const at = editor.selection.from;
		const { attrs } = editor.doc.nodeAt(at)!;
		const tr = editor.tr.setNodeMarkup(at, undefined, { ...attrs, widthPx });
		editor = editor.apply(tr.setSelection(NodeSelection.create(tr.doc, at)));
	};
	editor = editor.apply(editor.tr.setSelection(NodeSelection.create(editor.doc, 1)));
	widen(20);
	expect(shown(editor)).toEqual([[10, 20], 20]);
	widen(30);
	expect(shown(editor)).toEqual([[10, 30], 30]);
});
