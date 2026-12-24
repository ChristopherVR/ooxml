// The one way an editor saves to a storage. Everything but the save itself loads on demand: most
// saves meet no newer version, so an editor's start-up holds only this.
import {
	saveToStorageResult,
	storageConflictOf,
	type DocumentSaveMeta,
	type DocumentStorage,
	type DocumentStoredVersion,
	type StoredSaveResult,
} from 'ooxml-core/embedding';

import { showNoticeBar } from '../notices/notice-bar';

export interface ConflictAwareSave {
	storage: DocumentStorage;
	bytes: Uint8Array;
	/** `merge` is the editor's own merger; the storage uses it when its host set none. */
	meta: DocumentSaveMeta;
	/** The element the conflict dialog opens in, for its theme and focus. */
	host: Node;
	locale(): string | undefined;
	/** The open document no longer is what `bytes` were made from. */
	isEdited(): boolean;
	/**
	 * Shows the file that was stored in place of the open content: the same file, without unsaved
	 * changes, with a new undo history (an undo must never take back what others wrote). Rejects,
	 * with the document as it was, when it cannot be replaced.
	 */
	showCombined(version: DocumentStoredVersion): Promise<void>;
	/** Opens the stored file afresh, as File > Open does, with the same storage. */
	openLatest(version: DocumentStoredVersion): Promise<void>;
	/** The element (the ribbon, say) under which to tell that edits of others were included. */
	noticeAfter?(): Element | null | undefined;
}

const SAVE_NOTICE = 'data-save-notice';
/** Takes away what the last save said, with the next one or with the document it was about. */
export function clearSaveNotice(anchor: Element | null | undefined, kept?: Element): void {
	for (const sibling of [...(anchor?.parentNode?.children ?? [])])
		if (sibling !== kept && sibling.hasAttribute(SAVE_NOTICE)) sibling.remove();
}

interface SaveNotice {
	lang: string;
	message: string;
	closeLabel: string;
}
function showSaveNotice(anchor: Element, { lang, message, closeLabel }: SaveNotice): void {
	const slot = anchor.ownerDocument.createElement('div');
	slot.setAttribute(SAVE_NOTICE, '');
	slot.lang = lang;
	// The anchor may itself be the notice of an earlier save.
	anchor.after(slot);
	clearSaveNotice(anchor, slot);
	showNoticeBar(slot, message, closeLabel);
}

export interface ConflictAwareResult extends Omit<StoredSaveResult, 'stored'> {
	/** The document now shows the stored file, which has the edits of others too. */
	isCombined?: boolean;
	/** The user gave up their edits; the latest version is open and nothing was saved. */
	isReopened?: boolean;
}

/** The result, with what to tell the user about it. */
export interface ConflictOutcome extends ConflictAwareResult {
	notice?: SaveNotice;
}

/** The user chose to keep editing. Nothing was saved, and there is no failure to report. */
export class SaveCancelledError extends Error {
	constructor(cause: unknown) {
		super('The save was cancelled. The document still has unsaved changes.', { cause });
		this.name = 'AbortError';
	}
}
export const isSaveCancelled = (error: unknown): boolean => error instanceof SaveCancelledError;

function announce(
	save: ConflictAwareSave,
	{ notice, ...result }: ConflictOutcome,
): ConflictAwareResult {
	const anchor = notice && save.noticeAfter?.();
	if (anchor) showSaveNotice(anchor, notice);
	return result;
}

/**
 * Saves, and settles what a newer stored version leads to: shows the combined file, or asks what to
 * do about a conflict and saves again with the answer. Rejects with {@link SaveCancelledError} when
 * the user keeps editing, and with the storage's error for every other failure. The document must
 * stay marked as changed after either.
 */
export async function saveResolvingConflicts(
	save: ConflictAwareSave,
): Promise<ConflictAwareResult> {
	let result: StoredSaveResult;
	clearSaveNotice(save.noticeAfter?.());
	try {
		result = await saveToStorageResult(save.storage, save.bytes, save.meta);
	} catch (error) {
		if (!storageConflictOf(error)) throw error;
		const resolution = await import('./conflict-resolution').catch(() => undefined);
		if (!resolution) throw error;
		const outcome = await resolution.resolveSaveConflict(save, error);
		if (!outcome) throw new SaveCancelledError(error);
		return announce(save, outcome);
	}
	const { stored, ...done } = result;
	if (!stored) return done;
	// Without the module the document stays as it is, and the next save combines again.
	const resolution = await import('./conflict-resolution').catch(() => undefined);
	return resolution ? announce(save, await resolution.settleStored(save, done, stored)) : done;
}
