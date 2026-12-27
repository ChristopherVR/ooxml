import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { EditorLocale } from './localization';
import { letsThrough } from './picture-format-commands';

/**
 * Whether the document's guards (protection, a locked control) refuse any change of the drawing at
 * `pos`. Asked before a dialog or a mode opens for it; the reason is said over the editor.
 */
export function refusesDrawingChange(
	view: EditorView,
	pos: number,
	protection: DocumentModel['protection'],
	locale: EditorLocale,
): boolean {
	const { state } = view;
	const node = state.doc.nodeAt(pos);
	if (!node) return true;
	const partName = `${node.attrs.partName}?`;
	const tr = state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, partName });
	if (letsThrough(state, tr)) return false;
	void import('./picture-image-edit').then((edit) => edit.showRefusal(view, protection, locale));
	return true;
}
