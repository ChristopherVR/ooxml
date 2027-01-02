import {
	carryMergeRecords,
	saveDocx,
	type Block,
	type DocumentModel,
	type InlineImage,
	type SaveOptions,
} from 'ooxml-core/docx';
import { docxCollaborationStack } from './collaboration-loader';
import { checkedModel, outgoingModel } from './current-model';
import type { EditorCore } from './editor-core';
import { modifiedStamp } from './editor-attributes';
import { savedTracking } from './forced-tracking';
import { protectWordCopy } from './protected-copies';

/**
 * Saves a projection with the template's original package and any pictures staged in the editor.
 * `copy` says that the bytes are not for the user's own file.
 */
export function saveEditorModel(
	core: EditorCore,
	projection: DocumentModel,
	output: 'source' | 'merged' | 'document' | 'template' | 'doc' = 'source',
	copy = output !== 'source',
): Promise<Uint8Array> {
	const { customization } = core.viewOptions;
	const checked = checkedModel(core, projection);
	// In a collaboration room forcing never writes the room's settings, so they are saved as is.
	const model =
		customization.forceTrackChanges && !core.collab.active
			? savedTracking(checked, customization.restoreTrackingOnSave, core.trackingAtOpen)
			: checked;
	const writer = writerOf(core, output);
	const write = (next: DocumentModel) => {
		// Last: what is told of the markup of others above goes by the numbers they have here.
		const saved = outgoingModel(core, next);
		carryMergeRecords(projection, saved);
		return writer(saved);
	};
	const { drawings, ownMarkup: own } = core.collab;
	if (!own || !drawings) return write(model);
	return drawings.save({
		own,
		raw: projection,
		checked,
		model,
		write,
		copy,
		// The old format refuses much that has nothing to do with who made it.
		search: output !== 'doc',
		pending: core.inserts.pendingMedia,
		tell: (messages, names) => docxCollaborationStack().reportLeftOut(core, messages, names),
	});
}

/** Writes a document with nothing but drawings of this one, as it is now, for copies of them. */
export function drawingsWriter(
	core: EditorCore,
): (drawings: readonly InlineImage[]) => Promise<Uint8Array> {
	const write = writerOf(core, 'document');
	const { sections: _sections, ...model } = core.model;
	return (drawings) => {
		const blocks = drawings.map((image, at): Block => ({
			...{ type: 'paragraph', id: `drawing-${at}`, runs: [{ text: '', image }] },
		}));
		return write({ ...model, blocks });
	};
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
