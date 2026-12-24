// The one way an editor saves to a storage. Everything but the save itself loads on demand: most
// saves meet no newer version, so an editor's start-up holds only this.
import {
	saveToStorageResult,
	storageConflictOf,
	type DocumentSaveMeta,
	type DocumentStorage,
	type DocumentStoredVersion,
	type StorageConflict,
	type StoredSaveResult,
} from 'ooxml-core/embedding';

import type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

export type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

/** Registers `<office-ui-save-conflict>`, which otherwise happens when a dialog opens. */
export const defineOfficeSaveConflict = async (): Promise<void> =>
	(await import('./conflict-dialog')).defineSaveConflict();

export interface OfficeSaveConflictOptions {
	/** An element of the app the dialog belongs to; it opens there, in its theme. */
	host?: Node;
	locale?: string;
	/** The storage's name in the texts, such as `OneDrive`. */
	provider?: string;
	/** The conflict that `request.choices` answered, to say why the user is asked again. */
	previous?: StorageConflict;
}

/** The conflict dialog alone, for a host that runs its own storage session. */
export async function askOfficeSaveConflict(
	request: SaveConflictRequest,
	{ host, locale, provider, previous }: OfficeSaveConflictOptions = {},
): Promise<SaveConflictAnswer> {
	const [{ askSaveConflict, problemAfterChoices }, { loadConflictText }] = await Promise.all([
		import('./conflict-resolution'),
		import('./conflict-text'),
	]);
	const { choices, conflict } = request;
	const problem = previous && choices && { key: problemAfterChoices(previous, conflict, choices) };
	return askSaveConflict(
		{ ...(problem ? { problem } : {}), ...request },
		await loadConflictText(locale, provider),
		host,
	);
}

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

export const SAVE_NOTICE = 'data-save-notice';
/** Takes away what the last save said, with the next one or with the document it was about. */
export function clearSaveNotice(anchor: Element | null | undefined, kept?: Element): void {
	for (const sibling of [...(anchor?.parentNode?.children ?? [])])
		if (sibling !== kept && sibling.hasAttribute(SAVE_NOTICE)) sibling.remove();
}

export interface ConflictAwareResult extends Omit<StoredSaveResult, 'stored'> {
	/** The document now shows the stored file, which has the edits of others too. */
	isCombined?: boolean;
	/** The user gave up their edits; the latest version is open and nothing was saved. */
	isReopened?: boolean;
}

/** The user chose to keep editing. Nothing was saved, and there is no failure to report. */
export class SaveCancelledError extends Error {
	constructor(cause: unknown) {
		super('The save was cancelled. The document still has unsaved changes.', { cause });
		this.name = 'AbortError';
	}
}
export const isSaveCancelled = (error: unknown): boolean => error instanceof SaveCancelledError;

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
		return resolution.resolveSaveConflict(save, error);
	}
	const { stored, ...done } = result;
	if (!stored) return done;
	// Without the module the document stays as it is, and the next save combines again.
	const resolution = await import('./conflict-resolution').catch(() => undefined);
	return resolution ? resolution.settleStored(save, done, stored) : done;
}
