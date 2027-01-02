// The saves an editor makes by itself while live changes are on: File > Save without its questions.
import {
	documentSaveMeta,
	documentSaveReason,
	saveToStorageResult,
	type DocumentStorage,
	type DocumentStoredVersion,
} from 'ooxml-core/embedding';
import { hasDetachedVbaEdits, type Workbook } from 'ooxml-core/xlsx';
import { isRoomUnread } from 'ooxml-core/xlsx/ui';
import type { EditorCore } from './editor-core';
import {
	beginSave,
	copyWarnings,
	currentSaveFormat,
	excelPackage,
	mergeExcelFiles,
	tellPivotsLeftOut,
} from './editor-files';
import { convertedSource, saveExtension, withExtension, workbookMime } from './file-commands';

const savedName = (core: EditorCore) =>
	withExtension(core.fileName, saveExtension('', core.workbook));

/** False wherever File > Save would ask, run a macro, or store another file than the open one. */
export function canSaveByItself(core: EditorCore): boolean {
	const { workbook, vba } = core;
	return (
		!!workbook &&
		!core.readOnly &&
		// What could not be read would be missing in the file of everybody.
		!isRoomUnread(workbook) &&
		!core.startedNew &&
		core.savePassword === undefined &&
		!core.customization.commands.has('file.save') &&
		!vba.hasProjectChanges &&
		!vba.handlesWorkbookEvents &&
		!hasDetachedVbaEdits(workbook) &&
		!convertedSource(workbook) &&
		currentSaveFormat(core) === 'xlsx' &&
		documentSaveReason(core.fileName, savedName(core), 'save') === 'save' &&
		copyWarnings(core, 'xlsx').length === 0
	);
}

/** The workbook as a save writes it, without telling anybody. */
export function workbookSnapshot(core: EditorCore): Promise<Uint8Array> {
	const workbook = core.workbook;
	if (!workbook) return Promise.reject(new Error('No workbook is open'));
	core.session?.calculation?.finish();
	return excelPackage(core, workbook, undefined, true);
}

const told = new WeakSet<Workbook>();

/**
 * Stores the workbook. Rejects with the error of the storage, a conflict included; the workbook then
 * stays unsaved. `show` shows a stored version that also has edits of others, and tells whether it
 * says anything new. Resolves with true when it does.
 */
export async function saveByItself(
	core: EditorCore,
	storage: DocumentStorage,
	show: (version: DocumentStoredVersion) => Promise<boolean>,
): Promise<boolean> {
	const { workbook, fileGeneration, revision } = core;
	if (!workbook) return false;
	const acknowledge = core.recovery?.saveAcknowledgement();
	const endSave = beginSave(core);
	try {
		core.session?.calculation?.finish();
		const bytes = await excelPackage(core, workbook, undefined, true, (names) => {
			// A PivotTable that cannot be written is left out of every save, but told once.
			if (told.has(workbook)) return;
			told.add(workbook);
			tellPivotsLeftOut(core, names);
		});
		if (core.fileGeneration !== fileGeneration) return false;
		if (!canSaveByItself(core)) throw new Error('The workbook changed during save.');
		const name = savedName(core);
		const { fileName, keepOriginal, stored } = await saveToStorageResult(storage, bytes, {
			...documentSaveMeta(name, 'save', workbookMime(name)),
			merge: mergeExcelFiles,
			isAutomatic: true,
		});
		// An edit made meanwhile is not in these bytes: the next save combines both.
		if (core.fileGeneration !== fileGeneration || keepOriginal || core.revision !== revision)
			return false;
		core.recovery?.stored(bytes);
		if (fileName !== name) core.fileName = fileName;
		acknowledge?.(core.fileName);
		core.dirty.set(false);
		if (!stored) return false;
		let isNew: boolean;
		try {
			isNew = await show(stored);
		} catch {
			// The user went on. Everything is stored, and what others wrote is shown with the next version.
			return false;
		}
		stored.shown();
		return isNew;
	} finally {
		endSave();
	}
}
