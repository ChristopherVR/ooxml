import { carryMergeRecords, type DocumentModel } from 'ooxml-core/docx';
import { withSeparateIds, type OwnMarkup } from 'ooxml-core/docx/ui';
import { docxCollaborationStack } from './collaboration-loader';
import type { EditorCore } from './editor-core';
import { docToModel } from './model-adapter';
import { schema } from './schema';

/** The editor's document model, brought up to date with a collaboration session's shared state. */
export function currentModel(core: EditorCore): DocumentModel {
	if (core.collab.yjs) {
		const model = core.collab.lists!.install(core.model);
		core.model = docToModel(core.collab.yjs.state(schema).doc, model, undefined, true);
		if (core.collab.yjs.sharedComments)
			core.model = { ...core.model, comments: core.collab.yjs.comments.all() };
	}
	return core.model;
}

/** `currentModel` as a file can hold it: every block has an id of its own. */
export const modelToSave = (core: EditorCore): DocumentModel => withSeparateIds(currentModel(core));

type Checked = WeakMap<DocumentModel, { own: OwnMarkup; model: DocumentModel }>;
const checkedModels: Checked = new WeakMap();
const outgoing: Checked = new WeakMap();

/** What `make` makes of `model` once the document was shared: the same object for the same model. */
function onceShared(
	core: EditorCore,
	model: DocumentModel,
	made: Checked,
	make: (own: OwnMarkup) => DocumentModel,
): DocumentModel {
	const own = core.collab.ownMarkup;
	if (!own) return model;
	let result = made.get(model);
	if (result?.own !== own) {
		result = { own, model: make(own) };
		carryMergeRecords(model, result.model);
		made.set(model, result);
	}
	return result.model;
}

/** `model` without the markup that a co-author's editor put in it (`withOwnMarkup`). */
export const checkedModel = (core: EditorCore, model: DocumentModel): DocumentModel =>
	onceShared(core, model, checkedModels, (own) =>
		docxCollaborationStack().withOwnMarkup(model, own),
	);

/**
 * `model` as it may leave the editor: once a document was shared, without the markup of others and
 * with small numbers for the lists people made in the room (`withSavedNumbers`).
 */
export const outgoingModel = (core: EditorCore, model: DocumentModel): DocumentModel =>
	onceShared(core, model, outgoing, () =>
		docxCollaborationStack().withSavedNumbers(checkedModel(core, model), core.fileLists),
	);
