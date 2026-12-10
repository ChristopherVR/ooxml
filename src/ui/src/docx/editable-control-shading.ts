import { editableControlRanges, editRestrictionOf } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core';
import type { ShadedRange } from './field-shading';

const readsOnly = (core: EditorCore): boolean => {
	const restriction = editRestrictionOf(core.model.protection);
	return restriction === 'readOnly' || restriction === 'comments';
};

/**
 * The ranges Print Layout shades for `highlightEditableControls`: the content controls the
 * reader can type in, none when the option is off, the body cannot be edited, or Restrict Editing
 * allows only reading or comments (typing is then refused in the controls too). Computed once per
 * document, since the pages are drawn again on every scroll.
 */
export function editableControlShading(core: EditorCore): () => readonly ShadedRange[] {
	let last: { doc: unknown; ranges: ShadedRange[] } | undefined;
	return () => {
		const doc = core.view?.state.doc;
		if (!doc || !core.highlightEditableControls || !core.canEditBody() || readsOnly(core))
			return [];
		if (last?.doc !== doc)
			last = {
				doc,
				ranges: editableControlRanges(doc).map((range) => ({
					...range,
					className: 'dve-print-editable-control',
				})),
			};
		return last.ranges;
	};
}
