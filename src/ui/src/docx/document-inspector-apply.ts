import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import {
	allowPersonalInformation,
	inspectDocument,
	removeDocumentInformation,
	type DocumentModel,
	type InspectionCategory,
} from 'ooxml-core/docx';
import { forcesTrackChanges, trackChangesPluginKey } from 'ooxml-core/docx/ui';
import { documentInformationJson } from './document-information-attr';
import { modelToDoc } from './model-adapter';
import type { DocumentInspectorHost } from './document-inspector-dialog';

/** The removal is never itself a tracked change, even with Track Changes on. */
const untracked = (tr: Transaction) =>
	tr.setMeta(trackChangesPluginKey, { tracked: true, replay: true });

/**
 * Inspect Document's Remove All as one undoable transaction: the changed body blocks are
 * replaced and every document attribute the removal changed (headers and footers, comments,
 * notes, properties) is set, so Undo brings all of it back. Null when nothing changes.
 */
export function documentInformationRemoval(
	state: EditorState,
	model: DocumentModel,
	categories: readonly InspectionCategory[],
): Transaction | null {
	const next = removeDocumentInformation(model, categories);
	if (next === model) return null;
	const doc = modelToDoc(next);
	const current = state.doc;
	const tr = closeHistory(state.tr);
	const start = current.content.findDiffStart(doc.content);
	if (start !== null) {
		const end = current.content.findDiffEnd(doc.content)!;
		// Overlapping ends (a repeated node) are clamped the way ProseMirror's own diffing does.
		const overlap = Math.max(0, start - Math.min(end.a, end.b));
		tr.replace(start, end.a + overlap, doc.slice(start, end.b + overlap));
	}
	for (const [key, value] of Object.entries(doc.attrs))
		if (current.attrs[key] !== value) tr.setDocAttribute(key, value);
	if (!tr.docChanged) return null;
	return untracked(tr);
}

/** Why a category cannot be removed now, or undefined when it can. */
export function removalBlocked(
	model: DocumentModel,
	category: InspectionCategory,
	editable: boolean,
): 'readOnly' | 'protected' | undefined {
	if (!editable) return 'readOnly';
	// Tracked-changes protection keeps every change and comment, as Review > Accept does.
	if (category === 'comments' && forcesTrackChanges(model.protection)) return 'protected';
	return undefined;
}

/**
 * Brings the document attribute in line with a property edited on File > Info, which is only in
 * the model, so that undoing the next step does not take the edit back.
 */
function syncInformation(view: EditorView, model: DocumentModel): void {
	const json = documentInformationJson(model);
	if (view.state.doc.attrs.documentInformation === json) return;
	const tr = view.state.tr.setDocAttribute('documentInformation', json);
	view.dispatch(untracked(tr).setMeta('addToHistory', false));
}

export interface InspectorActions extends Omit<DocumentInspectorHost, 'model' | 'restoreFocus'> {
	/** Lets personal information be saved again, as one undoable step; false when it could not. */
	allowPersonalInformation(): boolean;
}

/** What File > Info does with the document's information, bound to the editor. */
export function inspectorActions(editor: {
	view(): EditorView | undefined;
	model(): DocumentModel;
	/** Read-only, collaborating or story-locking protection rules out every removal. */
	canEdit(): boolean;
	reportError(cause: unknown): void;
}): InspectorActions {
	const editable = () => Boolean(editor.view()?.editable) && editor.canEdit();
	return {
		allowPersonalInformation: () => {
			const view = editor.view();
			if (!view || !editable()) return false;
			syncInformation(view, editor.model());
			const next = documentInformationJson(allowPersonalInformation(editor.model()));
			const tr = closeHistory(view.state.tr).setDocAttribute('documentInformation', next);
			view.dispatch(untracked(tr));
			return !editor.model().packageInformation?.removePersonalInformation;
		},
		blocked: (category) => removalBlocked(editor.model(), category, editable()),
		remove: (category) => {
			const view = editor.view();
			if (!view || removalBlocked(editor.model(), category, editable())) return false;
			try {
				syncInformation(view, editor.model());
				const tr = documentInformationRemoval(view.state, editor.model(), [category]);
				if (tr) view.dispatch(tr);
				// A guard may have filtered the transaction: report only what was really removed.
				return !inspectDocument(editor.model(), [category])[0]?.findings.length;
			} catch (cause) {
				editor.reportError(cause);
				return false;
			}
		},
	};
}
