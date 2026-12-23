import { carryMergeRecords, type DocumentModel } from 'ooxml-core/docx';
import { withSeparateIds, type OwnMarkup } from 'ooxml-core/docx/ui';
import { docxCollaborationStack } from './collaboration-loader';
import type { EditorCore } from './editor-core';
import { docToModel } from './model-adapter';
import { schema } from './schema';

/** The editor's document model, brought up to date with a collaboration session's shared state. */
export function currentModel(core: EditorCore): DocumentModel {
	if (core.collab.yjs) {
		const model = core.collab.yjs.listDefinitions.install(core.model);
		core.model = docToModel(core.collab.yjs.state(schema).doc, model, undefined, true);
		if (core.collab.yjs.sharedComments)
			core.model = { ...core.model, comments: core.collab.yjs.comments.all() };
	}
	return core.model;
}

/** `currentModel` as a file can hold it: every block has an id of its own. */
export const modelToSave = (core: EditorCore): DocumentModel => withSeparateIds(currentModel(core));

const outgoing = new WeakMap<DocumentModel, { own: OwnMarkup; model: DocumentModel }>();

/**
 * `model` as it may leave the editor: once a document was shared, without the markup that a
 * co-author's editor put in it (`withOwnMarkup`). The same object for the same model.
 */
export function outgoingModel(core: EditorCore, model: DocumentModel): DocumentModel {
	const own = core.collab.ownMarkup;
	if (!own) return model;
	let checked = outgoing.get(model);
	if (checked?.own !== own) {
		checked = { own, model: docxCollaborationStack().withOwnMarkup(model, own) };
		carryMergeRecords(model, checked.model);
		outgoing.set(model, checked);
	}
	return checked.model;
}
