// The save the editor makes by itself: File > Save to the same storage, but it asks nothing, moves
// nothing and tells nobody. What it cannot do by itself is left to the user's File > Save.
import {
	documentSaveMeta,
	documentSaveReason,
	saveToStorageResult,
	type DocumentStorage,
} from 'ooxml-core/embedding';
import { mergeWordFiles } from '../editor-chrome';
import type { EditorCore } from '../editor-core';
import { savedWordFileName, withExtension } from '../file-commands';
import type { LiveChanges } from '../live-changes';
import type { ShownVersion } from './show';

/** File > Save would neither ask, nor make a copy, nor give the file another name. */
export function canSaveQuietly(core: EditorCore): boolean {
	const { loaded, recovery, shell } = core;
	const { chrome } = shell;
	if (!loaded || !chrome || core.readOnly || chrome.startedNew) return false;
	if (core.viewOptions.customization.fileCommands.has('save')) return false;
	if (
		recovery?.requiresCopy ||
		loaded.requiresConversionCopy ||
		loaded.encryptedSource ||
		core.requiresMacroCopy ||
		core.requiresSignatureCopy ||
		core.vba.hasProjectChanges
	)
		return false;
	const { sourceName } = chrome;
	return documentSaveReason(sourceName, withExtension(sourceName, core.wordExtension)) === 'save';
}

/** Resolves with true when it also showed what others stored. */
export async function saveQuietly(
	core: EditorCore,
	live: LiveChanges,
	storage: DocumentStorage,
	show: (version: ShownVersion) => Promise<boolean>,
): Promise<boolean> {
	const chrome = core.shell.chrome!;
	const { openedFile, fileGeneration } = core;
	const { edits } = live;
	const isCurrent = () => core.openedFile === openedFile;
	// A room joined meanwhile may show other content than the bytes saved.
	const isEdited = () => live.edits !== edits || core.fileGeneration !== fileGeneration;
	const acknowledge = core.recovery?.saveAcknowledgement();
	const endSave = chrome.beginSave(true);
	try {
		const bytes = await live.element.save();
		const name = await savedWordFileName(chrome.fileName, bytes);
		if (!isCurrent()) return false;
		if (documentSaveReason(chrome.sourceName, name) !== 'save')
			throw new Error('The document has to be saved under another name.');
		const { fileName, keepOriginal, stored } = await saveToStorageResult(storage, bytes, {
			...documentSaveMeta(name),
			isAutomatic: true,
			merge: mergeWordFiles,
		});
		if (!isCurrent() || keepOriginal) return false;
		core.recovery?.stored(bytes);
		let isNew = false;
		if (stored && !isEdited())
			try {
				isNew = await show({ bytes: stored.bytes, hasUnsaved: false });
				stored.shown();
			} catch {
				// Edited or busy: the document stays as it is, and what others wrote is received later.
			}
		if (!isCurrent()) return isNew;
		if (fileName !== chrome.fileName) chrome.fileName = fileName;
		live.isUnstored = isEdited();
		chrome.setSaveState(isEdited() ? 'dirty' : 'saved');
		if (!isEdited()) acknowledge?.(chrome.fileName);
		return isNew;
	} catch (error) {
		if (isCurrent()) core.collab.drawings?.notSaved();
		throw error;
	} finally {
		endSave();
	}
}
