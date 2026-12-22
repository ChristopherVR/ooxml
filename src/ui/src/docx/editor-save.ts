import { carryMergeRecords, saveDocx, type DocumentModel, type SaveOptions } from 'ooxml-core/docx';
import { LEFT_OUT_MESSAGE } from 'ooxml-core/collab/light';
import { translateCollabText } from 'ooxml-core/i18n';
import { outgoingModel } from './current-model';
import type { EditorCore } from './editor-core';
import { modifiedStamp } from './editor-attributes';
import { emit } from './events';
import { savedTracking } from './forced-tracking';
import { protectWordCopy } from './protected-copies';

/** The shared documents whose user was told that saving wrote some of the content as its text. */
const told = new WeakSet<object>();

/** Saves a projection with the template's original package and any pictures staged in the editor. */
export function saveEditorModel(
	core: EditorCore,
	projection: DocumentModel,
	output: 'source' | 'merged' | 'document' | 'template' | 'doc' = 'source',
): Promise<Uint8Array> {
	const { customization } = core.viewOptions;
	const checked = outgoingModel(core, projection);
	const own = core.collab.ownMarkup;
	const tell = () => {
		if (!own || told.has(own)) return;
		told.add(own);
		emit(core.element, 'document-warning', translateCollabText(LEFT_OUT_MESSAGE, core.locale));
	};
	if (checked !== projection) tell();
	// In a collaboration room forcing never writes the room's settings, so they are saved as is.
	const model =
		customization.forceTrackChanges && !core.collab.active
			? savedTracking(checked, customization.restoreTrackingOnSave, core.trackingAtOpen)
			: checked;
	const writer = writerOf(core, output);
	const write = (next: DocumentModel) => {
		carryMergeRecords(projection, next);
		return writer(next);
	};
	const { drawings } = core.collab;
	return own && drawings ? drawings.save(own, model, write, tell) : write(model);
}

/** Writes models as `output`, with the pictures staged now. */
function writerOf(
	core: EditorCore,
	output: 'source' | 'merged' | 'document' | 'template' | 'doc',
): (model: DocumentModel) => Promise<Uint8Array> {
	const pending = new Map([...core.inserts.pendingMedia, ...(core.collab.yjs?.media.all() ?? [])]);
	const media = pending.size ? pending : undefined;
	const source = core.loaded;
	return (model) => {
		if (output === 'doc') {
			if (source?.binarySource !== 'doc' || media)
				throw new Error('The original Word 97-2003 format cannot carry these changes.');
			if (!core.vba.hasProjectChanges) return source.save(model, media);
			const edit = core.vba.binaryProjectEdit('word');
			if (!source.saveBinaryWithVba || !edit)
				throw new Error('Save a .docm copy to keep the VBA changes.');
			return source.saveBinaryWithVba(model, edit.project).then((bytes) => {
				if (!edit.current() || core.loaded !== source)
					throw new Error('The VBA project changed while saving.');
				return bytes;
			});
		}
		// A merge recipient receives a DOCX. Never carry the author's template project into it.
		const destination: SaveOptions =
			output === 'merged'
				? { packageKind: 'document' as const, vbaProject: null }
				: output === 'source'
					? {}
					: { packageKind: output };
		if (source) {
			const options = { ...destination, modified: modifiedStamp(core.reviewAuthor) };
			// A converted Word 97-2003 document uses its DOCX writer.
			const bytes = source.saveDocx
				? source.saveDocx(model, media, options)
				: source.save(model, media, options);
			return output === 'merged' && source.encryptedSource
				? bytes.then((plain) => protectWordCopy(source, plain))
				: bytes;
		}
		return saveDocx(model, media, destination);
	};
}
