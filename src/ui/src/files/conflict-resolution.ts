// What `saveResolvingConflicts` loads once a save met a newer version: the dialog, saving again with
// its answer, and showing the file that was stored.
import {
	saveToStorageResult,
	storageConflictOf,
	type DocumentStoredVersion,
	type MergeChoices,
	type StorageConflict,
	type StoredSaveResult,
} from 'ooxml-core/embedding';
import { queueMessageDialog, type MessageDialogHost } from '../dialog/message-dialogs';
import type { OfficeMessageDialogResult } from '../dialog/message-dialog';
import {
	defineSaveConflict,
	type OfficeUiSaveConflict,
	type SaveConflictAnswer,
	type SaveConflictRequest,
	type SaveConflictResultDetail,
} from './conflict-dialog';
import { loadConflictText, type ConflictText } from './conflict-text';
import { nameWithNote } from './conflict-versions';
import { downloadFile } from './download';
import { showNoticeBar } from '../notices/notice-bar';
import {
	clearSaveNotice,
	SAVE_NOTICE,
	SaveCancelledError,
	type ConflictAwareResult,
	type ConflictAwareSave,
} from './save-conflicts';

/** Shows `<office-ui-save-conflict>` and resolves with the user's answer. */
export function askSaveConflict(
	request: SaveConflictRequest,
	text: ConflictText,
	host?: MessageDialogHost,
): Promise<SaveConflictAnswer> {
	return queueMessageDialog<SaveConflictAnswer>({
		tag: 'office-ui-save-conflict',
		define: defineSaveConflict,
		host,
		configure: (dialog) => (dialog as OfficeUiSaveConflict).open(request, text),
		result: (detail: OfficeMessageDialogResult) => (detail as SaveConflictResultDetail).answer,
		fallback: { action: 'cancel' },
	});
}

const sameBytes = (a: Uint8Array, b: Uint8Array) =>
	a.length === b.length && a.every((value, index) => value === b[index]);

/** Why the user is asked again after saving with `choices` met `next`. */
export function problemAfterChoices(
	previous: StorageConflict,
	next: StorageConflict,
	choices: MergeChoices,
): 'again' | 'more' | 'failed' {
	const overlaps = next.overlaps ?? [];
	// Every place it asks about was already chosen: asking again would go round in circles.
	if (overlaps.every(({ id }) => Object.hasOwn(choices, id))) return 'failed';
	return sameBytes(previous.remote.bytes, next.remote.bytes) ? 'more' : 'again';
}

const reasonOf = (error: unknown) => (error instanceof Error ? error.message : undefined);

export async function resolveSaveConflict(
	save: ConflictAwareSave,
	failure: unknown,
): Promise<ConflictAwareResult> {
	const { storage, bytes, meta, host } = save;
	const text = await loadConflictText(save.locale(), storage.label);
	let conflict = storageConflictOf(failure)!;
	let choices: MergeChoices | undefined;
	let problem: SaveConflictRequest['problem'];
	const failed = (key: NonNullable<typeof problem>['key'], error?: unknown) => {
		const reason = reasonOf(error);
		problem = { key, ...(reason ? { reason } : {}) };
	};
	while (true) {
		const answer = await askSaveConflict(
			{
				conflict,
				fileName: meta.fileName,
				mine: bytes,
				canCopy: true,
				canReload: !!storage.reload,
				...(choices ? { choices } : {}),
				...(problem ? { problem } : {}),
			},
			text,
			host,
		);
		problem = undefined;
		if (answer.action === 'cancel') throw new SaveCancelledError(failure);
		if (answer.action === 'latest') {
			// Edits made since are in no version that was kept: they must not go with the others.
			if (save.isEdited()) {
				failed('editedMeanwhile');
				continue;
			}
			try {
				downloadFile(document, bytes, nameWithNote(meta.fileName, text.t('mine')));
				const latest = await storage.reload!();
				await save.openLatest(latest);
				latest.shown();
				return { fileName: latest.fileName, keepOriginal: false, isReopened: true };
			} catch (error) {
				failed('latestFailed', error);
				continue;
			}
		}
		if (answer.action === 'copy') {
			const { fileName, keepOriginal } = await saveToStorageResult(storage, bytes, {
				...meta,
				fileName: nameWithNote(meta.fileName, 'copy'),
				reason: 'saveAs',
			}).catch((error: unknown) => {
				failed('copyFailed', error);
				return { fileName: '', keepOriginal: false };
			});
			if (problem) continue;
			return { fileName, keepOriginal };
		}
		// Earlier choices stay: a merge in two steps asks for those of one step at a time.
		const picked = { ...choices, ...answer.choices };
		choices = picked;
		try {
			const { stored, ...done } = await saveToStorageResult(storage, bytes, {
				...meta,
				choices: picked,
			});
			return stored ? await settleStored(save, done, stored, text) : done;
		} catch (error) {
			const next = storageConflictOf(error);
			if (next) {
				failed(problemAfterChoices(conflict, next, picked));
				conflict = next;
			} else failed('saveFailed', error);
		}
	}
}

/**
 * The stored file also has edits of others: show it, unless the user edited on. They then keep
 * their document with its unsaved changes, and the next save combines it with the stored file again.
 */
export async function settleStored(
	save: ConflictAwareSave,
	done: Omit<StoredSaveResult, 'stored'>,
	stored: DocumentStoredVersion,
	text?: ConflictText,
): Promise<ConflictAwareResult> {
	const { t, lang } = text ?? (await loadConflictText(save.locale(), save.storage.label));
	let isCombined = false;
	if (!save.isEdited())
		try {
			await save.showCombined(stored);
			stored.shown();
			isCombined = true;
		} catch {
			// Read-only, shared in a room, or edited while it was read: the document stays as it is.
		}
	const anchor = save.noticeAfter?.();
	if (anchor) {
		const slot = anchor.ownerDocument.createElement('div');
		slot.setAttribute(SAVE_NOTICE, '');
		slot.lang = lang;
		// The anchor may itself be the notice of an earlier save.
		anchor.after(slot);
		clearSaveNotice(anchor, slot);
		showNoticeBar(slot, t(isCombined ? 'shown' : 'notShown'), t('close'));
	}
	return { ...done, isCombined };
}
