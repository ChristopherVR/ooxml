/**
 * Where a saved presentation goes: the host's storage when the viewer has one (`storage` prop,
 * see `ooxml-core/embedding`), else a browser download. Every binding's Save / Save As path calls
 * this once, so routing a save to the host is decided in one place.
 */
import {
	documentMimeType,
	documentSaveMeta,
	documentSaveReason,
	saveToStorageResult,
	createLazyMerger,
	type DocumentSaveReason,
	type DocumentStorage,
} from 'ooxml-core/embedding';

import { mergePptxSnapshots } from 'ooxml-core/pptx';

import {
	isSaveCancelled,
	saveResolvingConflicts,
	type ConflictAwareResult,
} from '../../files/save-conflicts';
import {
	autosaveSnapshotMark,
	autosaveSourcesChanged,
	type AutosaveSnapshotMark,
} from '../render/autosave-tick';
import {
	takeSaveWarningToasts,
	type CompatibilityWarningToast,
} from '../render/compatibility-warning-toasts';
import type { SavingDeck } from '../render/deck-replacement';
import { INLINE_EDITOR_SELECTOR } from '../render/context-menu-target';
import { presentationOutputFormats, presentationCopies } from '../render/vba-save';
import {
	savedPresentationFileName,
	type SavedPresentationFormat,
} from '../render/presentation-file-kinds';
import { downloadBlob } from './download-helpers';

export type { DocumentSaveMeta, DocumentSaveReason, DocumentStorage } from 'ooxml-core/embedding';

/** The formats a viewer saves (`SavedPresentationFormat` of the render layer). */
export type PresentationSaveFormat = SavedPresentationFormat;

/**
 * The MIME type a saved presentation is offered under, by format: legacy `.ppt` is an OLE2
 * compound file with its own type, and `.ppsx` / `.pptm` have theirs (`documentMimeType`).
 */
export function presentationSaveMimeType(format: PresentationSaveFormat): string {
	return documentMimeType(`presentation.${format}`);
}

export function presentationSavedFormat(
	bytes: Uint8Array,
	requested: PresentationSaveFormat,
): PresentationSaveFormat {
	return presentationOutputFormats.get(bytes) ?? requested;
}

export { isSaveCancelled };

export interface DeliverSavedPresentationInput {
	/** The host's storage; undefined (or null) downloads the file. */
	storage?: DocumentStorage | null | undefined;
	bytes: Uint8Array;
	format: PresentationSaveFormat;
	/** The name to save under, normally `savedPresentationFileName(source, format)`. */
	fileName: string;
	/** Before conversion or normalization of the extension. */
	sourceName?: string | undefined;
	/** A binding with its own download service may supply it here. */
	download?: (name: string, format: PresentationSaveFormat) => void;
	/** The command that saved: File > Save (`save`) or a Save As entry (`saveAs`), whatever the format. */
	reason: DocumentSaveReason;
	/** Shows what the delivered file lost, in the binding's compatibility toast stack. */
	notify?: ((toast: CompatibilityWarningToast) => void) | undefined;
	/** The open presentation, when it is what is saved. */
	open?: SavedOpenPresentation | undefined;
}

export interface SavedOpenPresentation {
	/**
	 * What `DeckReplacement.saveStarted` gave when the save started: where a conflict is asked about
	 * and the stored version shown. Without it a conflict is only an error.
	 */
	deck?: SavingDeck | undefined;
	/** Whether it was edited since the saved bytes were made. */
	isEdited: () => boolean;
	/** `bytes` are in the file and the presentation has nothing newer: it has no unsaved changes. */
	saved: (bytes: Uint8Array) => void;
}

/** Combines the presentation with a newer stored version of it. */
export const mergePowerPointFiles = createLazyMerger(async () => mergePptxSnapshots);

/**
 * Hands the saved bytes to `storage.save()` when the viewer has a storage, else starts a browser
 * download. Resolves with the name the document was saved under (the one the host reported, if
 * any). Rejects when the storage does; a download never rejects.
 */
export async function deliverSavedPresentation(
	input: DeliverSavedPresentationInput,
): Promise<string> {
	return (await deliverPresentationResult(input)).fileName;
}

/** Only an adopted save may clear the open deck's dirty state and recovery snapshot. */
export async function deliverPresentationResult(input: DeliverSavedPresentationInput) {
	const result: ConflictAwareResult = await deliver(input);
	const { open, storage } = input;
	// A slow save may land after another presentation was opened: nothing it did is about that one.
	if (open && !result.keepOriginal && !result.isReopened && (open.deck?.isOpen() ?? true)) {
		if (!result.isCombined && !open.isEdited()) open.saved(input.bytes);
		if (storage) open.deck?.savedAs(result.fileName, storage);
	}
	if (input.notify) takeSaveWarningToasts(input.bytes).forEach(input.notify);
	return result;
}

/** The name, the format and the reason that `bytes` are saved with. */
function saveTarget(
	input: Pick<
		DeliverSavedPresentationInput,
		'bytes' | 'format' | 'fileName' | 'sourceName' | 'reason'
	>,
) {
	const { bytes } = input;
	const format = presentationSavedFormat(bytes, input.format);
	let fileName =
		format === input.format ? input.fileName : savedPresentationFileName(input.fileName, format);
	const keepOriginal = presentationCopies.has(bytes);
	const source = input.sourceName?.split(/[\\/]/).pop() ?? '';
	if (keepOriginal && (!source || fileName.toLowerCase() === source.toLowerCase()))
		fileName = fileName.replace(/(\.[^./\\]+)$/, '-copy$1');
	const mimeType = presentationSaveMimeType(format);
	const reason = keepOriginal ? 'saveAs' : documentSaveReason(source, fileName, input.reason);
	const meta = {
		...documentSaveMeta(fileName, reason, mimeType),
		...(keepOriginal ? { keepOriginal: true } : {}),
	};
	return { format, fileName, keepOriginal, mimeType, meta };
}

/**
 * File > Save without a question, for live changes: the storage gets the bytes, or this gives
 * `undefined` when File > Save would write a separate copy or another file. Rejects with the
 * storage's error, a conflict included.
 */
export async function deliverAutomaticSave(input: {
	storage: DocumentStorage;
	bytes: Uint8Array;
	fileName: string | undefined;
}) {
	const { storage, bytes } = input;
	const { keepOriginal, meta } = saveTarget({
		bytes,
		format: 'pptx',
		fileName: savedPresentationFileName(input.fileName, 'pptx'),
		sourceName: input.fileName,
		reason: 'save',
	});
	if (keepOriginal || meta.reason !== 'save') return undefined;
	const result = await saveToStorageResult(storage, bytes, {
		...meta,
		merge: mergePowerPointFiles,
		isAutomatic: true,
	});
	return result.keepOriginal
		? undefined
		: { ...result, warnings: () => takeSaveWarningToasts(bytes) };
}

async function deliver(input: DeliverSavedPresentationInput): Promise<ConflictAwareResult> {
	const { storage, bytes, open } = input;
	const target = saveTarget(input);
	const { format, fileName, keepOriginal, meta } = target;
	if (storage) {
		if (!open?.deck) {
			const { stored: _, ...done } = await saveToStorageResult(storage, bytes, meta);
			return done;
		}
		const { deck } = open;
		const { host, t } = deck.dialog();
		const show: SavingDeck['showStored'] = async (version, adopt) => {
			if (!deck.isOpen()) throw new Error('Another presentation was opened');
			await deck.showStored(version, adopt);
		};
		return saveResolvingConflicts({
			storage,
			bytes,
			meta: { ...meta, merge: mergePowerPointFiles },
			host: host ?? document.body,
			locale: () => t('pptx.common.languageTag'),
			isEdited: () =>
				!deck.isOpen() ||
				// Text being typed is in no saved bytes yet.
				open.isEdited() ||
				!!(host as Element | undefined)?.querySelector(INLINE_EDITOR_SELECTOR),
			showCombined: (version) => show(version, () => open.saved(version.bytes)),
			openLatest: (version) => show(version),
			noticeAfter: () => (deck.isOpen() ? deck.noticeAfter() : null),
		});
	}
	if (input.download) input.download(fileName, format);
	else downloadBlob(new Blob([bytes as BlobPart], { type: target.mimeType }), fileName);
	return { fileName, keepOriginal };
}

/** Toast code of a failed Save / Save As (the host's storage rejected, or serialising failed). */
export const SAVE_FAILED_TOAST_CODE = 'SAVE_FAILED';

/** The notice every binding shows when a Save / Save As fails, in its compatibility toast stack. */
export const SAVE_FAILED_TOAST: CompatibilityWarningToast = {
	id: 'save-failed',
	code: SAVE_FAILED_TOAST_CODE,
	severity: 'warning',
	messageKey: 'pptx.autosave.saveFailed',
};

/** The message a binding reports to the host's `error` event for a failed save. */
export function saveFailureMessage(error: unknown): string {
	const detail = error instanceof Error ? error.message : String(error);
	return detail ? `Save failed: ${detail}` : 'Save failed';
}

/** `toasts` with the save-failure notice first (once), for a binding's toast stack. */
export function withSaveFailureToast(
	toasts: readonly CompatibilityWarningToast[],
): CompatibilityWarningToast[] {
	return [SAVE_FAILED_TOAST, ...toasts.filter((toast) => toast.id !== SAVE_FAILED_TOAST.id)];
}

/**
 * The document a Save serialised, captured from the same values a binding's autosave watches (the
 * slides array, the template-element map and whatever else its serializer reads; each is
 * reassigned, never mutated, on an edit).
 */
export type SavedPresentationRevision = AutosaveSnapshotMark;

/** Capture the revision a Save is about to write. Call it right before serialising. */
export function savedPresentationRevision(sources: readonly unknown[]): SavedPresentationRevision {
	return autosaveSnapshotMark('', sources);
}

/**
 * Whether a Save that has just landed (the host's storage resolved, or the download started)
 * leaves the editor clean: true only when nothing was edited while it was in flight. An edit made
 * during a slow upload stays unsaved, and a failed save never reaches this, so it stays unsaved too.
 */
export function isCleanAfterSave(
	revision: SavedPresentationRevision,
	sources: readonly unknown[],
): boolean {
	return !autosaveSourcesChanged(revision, sources);
}
