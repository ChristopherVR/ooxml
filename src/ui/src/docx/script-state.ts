import { resolveRunFormatting } from 'ooxml-core/docx';
import type { EditorState } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { runOf, styleModelOf } from './run-styles';
import { schema } from './schema';
import { forSelectedNodes } from './selected-nodes';

export type Script = 'none' | 'superscript' | 'subscript';

/** Effective script formatting, including paragraph/character styles and typing marks. */
export function selectionScript(state: EditorState): Script | null {
	const model = styleModelOf(state);
	const values = new Set<Script>();
	const add = (text: ProseMirrorNode, paragraph: ProseMirrorNode) => {
		const run = runOf(text);
		const align =
			run && model
				? resolveRunFormatting(run, {
						runCatalog: model.characterStyles,
						paragraphCatalog: model.paragraphStyles,
						paragraphStyleId: paragraph.attrs.style || undefined,
					}).verticalAlign
				: run?.verticalAlign;
		values.add(align === 'superscript' || align === 'subscript' ? align : 'none');
	};
	if (!state.selection.empty)
		forSelectedNodes(state, (node, _pos, _range, parent) => {
			if (node.isInline && node.type.name !== 'equation' && parent) add(node, parent);
		});
	if (!values.size)
		add(
			schema.text('x', state.storedMarks ?? state.selection.$from.marks()),
			state.selection.$from.parent,
		);
	return values.size === 1 ? [...values][0]! : null;
}
