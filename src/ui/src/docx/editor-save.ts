import { saveDocx, type DocumentModel, type SaveOptions } from 'ooxml-core/docx';
import { outgoingModel } from './current-model';
import type { EditorCore } from './editor-core';
import { modifiedStamp } from './editor-attributes';
import { savedTracking } from './forced-tracking';
import { protectWordCopy } from './protected-copies';

/** Saves a projection with the template's original package and any pictures staged in the editor. */
export function saveEditorModel(
	core: EditorCore,
	projection: DocumentModel,
	output: 'source' | 'merged' | 'document' | 'template' | 'doc' = 'source',
): Promise<Uint8Array> {
	const { customization } = core.viewOptions;
	const checked = outgoingModel(core, projection);
	// In a collaboration room forcing never writes the room's settings, so they are saved as is.
	const model =
		customization.forceTrackChanges && !core.collab.active
			? savedTracking(checked, customization.restoreTrackingOnSave, core.trackingAtOpen)
			: checked;
	const pending = new Map([...core.inserts.pendingMedia, ...(core.collab.yjs?.media.all() ?? [])]);
	const media = pending.size ? pending : undefined;
	if (output === 'doc') {
		const source = core.loaded;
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
	if (core.loaded) {
		const options = { ...destination, modified: modifiedStamp(core.reviewAuthor) };
		// A converted Word 97-2003 document uses its DOCX writer.
		const source = core.loaded;
		const bytes = core.loaded.saveDocx
			? core.loaded.saveDocx(model, media, options)
			: core.loaded.save(model, media, options);
		return output === 'merged' && source.encryptedSource
			? bytes.then((plain) => protectWordCopy(source, plain))
			: bytes;
	}
	return saveDocx(model, media, destination);
}
