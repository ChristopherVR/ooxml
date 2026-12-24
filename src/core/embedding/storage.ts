/**
 * Host-owned storage: the contract a host application implements to take over where an embedded
 * editor reads, saves and keeps recovery copies of its document.
 *
 * Every product element (`<docx-editor>`, `<xlsx-editor>`, `<visio-viewer>` and the PowerPoint
 * viewer of each binding) accepts a {@link DocumentStorage} as its `storage` property. When it is
 * set, File > Save hands the saved bytes to {@link DocumentStorage.save} instead of downloading
 * them, File > Open asks {@link DocumentStorage.open} instead of showing the browser's file picker,
 * and AutoRecover keeps its recovery copies through the
 * recovery methods instead of the library's own IndexedDB database. The cancelable
 * `file-command` event still fires first: a host that prevents it handles the command itself and
 * the storage is not called.
 *
 * DOM-free and format-neutral: the editors only pass bytes, a file name and a reason.
 */

import type { MergeChoices, StorageMerger } from './versioned-storage';

/**
 * A command of the File backstage, title bar or a shortcut, announced as the cancelable
 * `file-command` event before the editor runs its default. Each product raises the subset it has
 * (see {@link WordFileCommand}, {@link ExcelFileCommand}, {@link VisioFileCommand}).
 */
export type FileCommand =
	| 'new'
	| 'open'
	| 'save'
	| 'saveAs'
	| 'export'
	| 'exportText'
	| 'exportPdf'
	| 'exportCsv'
	| 'print'
	| 'share'
	| 'close';

/** The File commands `<docx-editor>` announces. */
export type WordFileCommand = Exclude<FileCommand, 'exportCsv'>;
/** The File commands `<xlsx-editor>` announces. */
export type ExcelFileCommand = Exclude<FileCommand, 'exportText' | 'exportPdf'>;
/** The File commands `<visio-viewer>` announces. */
export type VisioFileCommand = Extract<FileCommand, 'new' | 'open' | 'save' | 'share'>;

/** The detail of a `file-command` event. */
export interface FileCommandDetail<C extends string = FileCommand> {
	command: C;
	/** Save As and the exports: the name the user chose, when there is one. */
	fileName?: string;
	/** `new` from a template (Excel): builds that document, for a host that opens it itself. */
	document?: () => Promise<DocumentOpenResult>;
}

/** The event name every editor uses for {@link FileCommandDetail}. */
export const FILE_COMMAND_EVENT = 'file-command';

/** Builds a {@link FileCommandDetail}, leaving `fileName` out rather than undefined. */
export function fileCommandDetail<C extends string>(
	command: C,
	fileName?: string,
): FileCommandDetail<C> {
	return fileName === undefined ? { command } : { command, fileName };
}

/**
 * Why an editor is saving: File > Save (or the Quick Access button, or Ctrl+S) or Save As. A document
 * started with File > New has no file yet, so its first save is `saveAs` whatever command ran: never
 * write it over the file that was open before. Before 3.0 that save arrived as `save`.
 */
export type DocumentSaveReason = 'save' | 'saveAs';

/** What an editor tells the host about the bytes it hands to {@link DocumentStorage.save}. */
export interface DocumentSaveMeta {
	/** The file name the editor would download as, extension included (`Report.docx`). */
	fileName: string;
	/** The MIME type of the bytes. */
	mimeType: string;
	reason: DocumentSaveReason;
	/** A Save As export that leaves the open file and its revision as the next Save target. */
	keepOriginal?: boolean;
	/**
	 * The editor saves by itself, because live changes are on: ask the user nothing, and reject with
	 * the conflict or the error instead. The editor goes on by itself, or tells the user.
	 */
	isAutomatic?: boolean;
	/**
	 * Set by an editor that shows save progress: a storage that uploads reports each step here, so
	 * a long upload is never silent. Optional on both sides.
	 */
	onProgress?: (progress: DocumentSaveProgress) => void;
	/**
	 * Saving again after a conflict: the version to take at each overlap that the rejected save
	 * reported (`conflict.overlaps`, see `storageConflictOf`), by its id. A storage that never
	 * reports overlaps never gets them.
	 */
	choices?: MergeChoices;
	/**
	 * The editor's own three-way merger for its format, loaded on first use. A storage that finds a
	 * newer version uses it when its host configured no merger; `merge: false` there still wins.
	 */
	merge?: StorageMerger;
}

/**
 * One step of a save in progress. `uploading` and `downloading` carry bytes (`total` when known);
 * `checking` means the save met a newer version and is looking at what changed; `merging` that it
 * is combining both sets of edits.
 */
export type DocumentSaveProgress =
	| { phase: 'uploading'; loaded: number; total: number }
	| { phase: 'checking' }
	| { phase: 'downloading'; loaded: number; total?: number }
	| { phase: 'merging' };

/** What {@link DocumentStorage.save} may report back. */
export interface DocumentSaveResult {
	/** The name the document now has, when the host chose another (a Save As dialog of its own). */
	fileName?: string;
	/** The host delivered a separate copy and kept the current file open. */
	keepOriginal?: boolean;
	/** The file now stored, when it also holds somebody else's edits: the editor should show it. */
	stored?: DocumentStoredVersion;
}

/** A stored version of the open file that the editor does not show yet. */
export interface DocumentStoredVersion {
	readonly bytes: Uint8Array;
	readonly fileName: string;
	/**
	 * The editor calls this once it shows `bytes`, before it saves again. Until then the storage
	 * keeps treating the next save as an edit of what the editor had, so nothing is overwritten.
	 */
	shown(): void;
}

/** What {@link DocumentLiveSource.watch} reports. */
export type DocumentLiveEvent =
	/** Someone stored a newer version: ask for it with {@link DocumentLiveSource.pull}. */
	| { type: 'changed' }
	/**
	 * How changes are noticed now: told by the service at once, by asking it regularly, or not at
	 * all because it cannot be reached (it is asked again by itself).
	 */
	| { type: 'connection'; connection: DocumentLiveConnection };
export type DocumentLiveConnection = 'push' | 'poll' | 'offline';

/** The newest stored version, combined with the editor's unsaved edits. It is stored nowhere. */
export interface DocumentLiveVersion extends DocumentStoredVersion {
	/** `bytes` hold edits that the stored file does not have: the document still has to be saved. */
	readonly hasUnsaved: boolean;
}

/**
 * The versions others store while the document is open. A storage has it when its host turned live
 * changes on; an editor then shows them as they arrive and saves its own edits without being asked.
 */
export interface DocumentLiveSource {
	/** Follows the open file until the returned function is called. */
	watch(listener: (event: DocumentLiveEvent) => void): () => void;
	/**
	 * Reads the newest version. `bytes` is the document with its unsaved edits, or undefined when it
	 * has none. Resolves with undefined when the editor already has everything. Rejects with a
	 * conflict, like a save, when the versions cannot be combined. Nothing is written, so this works
	 * while the service refuses saves, for example because the file is open in Office.
	 */
	pull(
		bytes: Uint8Array | undefined,
		options?: { merge?: StorageMerger; signal?: AbortSignal },
	): Promise<DocumentLiveVersion | undefined>;
}

/** Whether a failed save only has to wait: the file is locked, as it is while Office has it open. */
export function isStorageLocked(error: unknown): boolean {
	return (error as { code?: unknown } | null | undefined)?.code === 'locked';
}

/** A document the host opened for the editor. */
export interface DocumentOpenResult {
	bytes: Uint8Array;
	fileName: string;
}

/** A recovery copy of a document with unsaved changes. */
export interface DocumentRecoveryEntry {
	/** The document id it is kept under (the editors use the file name or the host's file path). */
	id: string;
	/** Restore separately when the source changed or cannot safely be replaced. */
	requiresCopy?: boolean;
	/** When it was written, in milliseconds since the epoch. */
	savedAt: number;
	bytes: Uint8Array;
}

/** A recovery copy without its bytes, as {@link DocumentStorage.listRecovery} returns it. */
export interface DocumentRecoveryInfo {
	id: string;
	savedAt: number;
	/** Size of the copy in bytes. */
	size: number;
}

/**
 * Storage a host supplies to an editor. Only {@link save} is required; each optional method the
 * host leaves out keeps the editor's own behaviour for it (the browser file picker for Open, the
 * library's IndexedDB for recovery copies). The recovery methods are used together: a host
 * provides `readRecovery`, `writeRecovery` and `clearRecovery`, or none of them.
 *
 * Every method may reject; the editor reports a failed save as an error and treats a failed
 * recovery read or write as "no copy kept".
 */
export interface DocumentStorage {
	/** The place's display name, such as `OneDrive`, for messages about it. */
	readonly label?: string;
	/**
	 * Store the saved document. Resolve once it is stored; reject to report the save as failed or
	 * canceled. Return `keepOriginal` for a separate copy. Any other success makes the document the
	 * file that was stored, named by the returned `fileName` or else `meta.fileName`, and a later
	 * save with the reason `save` means that file.
	 */
	save(bytes: Uint8Array, meta: DocumentSaveMeta): Promise<DocumentSaveResult | void>;
	/**
	 * The latest stored version of the open file, for a user who gives up their own edits after a
	 * conflict. Reading it changes nothing until {@link DocumentStoredVersion.shown}. An editor
	 * offers this only when the storage has it.
	 */
	reload?(): Promise<DocumentStoredVersion>;
	/** Changes by others while the file is open. Absent when the host did not turn them on. */
	readonly live?: DocumentLiveSource;
	/** File > Open: resolve with the document to open, or undefined when the user canceled. */
	open?(): Promise<DocumentOpenResult | undefined>;
	/** The recovery copy kept under `id`, if any. */
	readRecovery?(id: string): Promise<DocumentRecoveryEntry | undefined>;
	/** Keep `entry` as the recovery copy of its id, replacing an earlier one. */
	writeRecovery?(entry: DocumentRecoveryEntry): Promise<void>;
	/** Remove the recovery copy kept under `id` (the document was saved or the copy discarded). */
	clearRecovery?(id: string): Promise<void>;
	/** Atomically replace or remove a specific version. Undefined expected means the
	 * slot must be empty. Return false if another window has changed it. */
	replaceRecovery?(
		id: string,
		expected: DocumentRecoveryEntry | undefined,
		next: DocumentRecoveryEntry | undefined,
	): Promise<boolean>;
	/** Every kept recovery copy, for a version-history or recovery list. Optional even then. */
	listRecovery?(): Promise<DocumentRecoveryInfo[]>;
}

/** The recovery methods of a storage that provides all three of them. */
export type DocumentRecoveryStore = Required<
	Pick<DocumentStorage, 'readRecovery' | 'writeRecovery' | 'clearRecovery'>
> &
	Pick<DocumentStorage, 'listRecovery' | 'replaceRecovery'>;

/** The storage's recovery store, or undefined when it does not provide one (use the default). */
export function recoveryStoreOf(
	storage: DocumentStorage | null | undefined,
): DocumentRecoveryStore | undefined {
	if (!storage?.readRecovery || !storage.writeRecovery || !storage.clearRecovery) return undefined;
	return storage as DocumentRecoveryStore;
}

/** True when `value` has the shape of a {@link DocumentStorage} (a `save` function). */
export function isDocumentStorage(value: unknown): value is DocumentStorage {
	return (
		typeof value === 'object' &&
		value !== null &&
		typeof (value as { save?: unknown }).save === 'function'
	);
}

const MIME_TYPES: Readonly<Record<string, string>> = {
	docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
	docm: 'application/vnd.ms-word.document.macroEnabled.12',
	dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
	dotm: 'application/vnd.ms-word.template.macroEnabled.12',
	doc: 'application/msword',
	xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
	xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
	xlam: 'application/vnd.ms-excel.addin.macroEnabled.12',
	xltm: 'application/vnd.ms-excel.template.macroEnabled.12',
	xltx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
	xlsb: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
	xls: 'application/vnd.ms-excel',
	xla: 'application/vnd.ms-excel',
	ods: 'application/vnd.oasis.opendocument.spreadsheet',
	csv: 'text/csv',
	pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
	pptm: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
	ppsx: 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
	ppsm: 'application/vnd.ms-powerpoint.slideshow.macroEnabled.12',
	potx: 'application/vnd.openxmlformats-officedocument.presentationml.template',
	potm: 'application/vnd.ms-powerpoint.template.macroEnabled.12',
	ppam: 'application/vnd.ms-powerpoint.addin.macroEnabled.12',
	ppt: 'application/vnd.ms-powerpoint',
	vsdx: 'application/vnd.ms-visio.drawing',
	vsdm: 'application/vnd.ms-visio.drawing.macroEnabled.12',
	vstx: 'application/vnd.ms-visio.template',
	vstm: 'application/vnd.ms-visio.template.macroEnabled.12',
	vsd: 'application/vnd.visio',
	txt: 'text/plain',
	json: 'application/json',
};

const fileExtension = (name: string) => /\.([^./\\]+)$/.exec(name.trim())?.[1]?.toLowerCase() ?? '';

/** A provider may update its open file by ID even when the editor supplies a new name. */
export function documentSaveReason(
	original: string,
	target: string,
	requested: DocumentSaveReason = 'save',
): DocumentSaveReason {
	const from = fileExtension(original);
	const to = fileExtension(target);
	return from && to && from !== to ? 'saveAs' : requested;
}

/** The MIME type of an Office file name by its extension; `application/octet-stream` otherwise. */
export function documentMimeType(fileName: string): string {
	const extension = fileExtension(fileName);
	return Object.hasOwn(MIME_TYPES, extension) ? MIME_TYPES[extension]! : 'application/octet-stream';
}

/** The {@link DocumentSaveMeta} for saving `fileName`, its MIME type taken from the extension. */
export function documentSaveMeta(
	fileName: string,
	reason: DocumentSaveReason = 'save',
	mimeType: string = documentMimeType(fileName),
): DocumentSaveMeta {
	return { fileName, mimeType, reason };
}

/**
 * Hands `bytes` to the storage and returns the file name the document has afterwards: the one the
 * host reported, else `meta.fileName`. Rejects when the storage does.
 */
export async function saveToStorage(
	storage: DocumentStorage,
	bytes: Uint8Array,
	meta: DocumentSaveMeta,
): Promise<string> {
	return (await saveToStorageResult(storage, bytes, meta)).fileName;
}

/** What a save did, with the name and the kind of save settled. */
export type StoredSaveResult = Required<Omit<DocumentSaveResult, 'stored'>> &
	Pick<DocumentSaveResult, 'stored'>;

/** Editors that can export copies also need to know whether to acknowledge the open document. */
export async function saveToStorageResult(
	storage: DocumentStorage,
	bytes: Uint8Array,
	meta: DocumentSaveMeta,
): Promise<StoredSaveResult> {
	const result = await storage.save(bytes, meta);
	const name = result?.fileName?.trim();
	return {
		fileName: name || meta.fileName,
		keepOriginal: !!(meta.keepOriginal || result?.keepOriginal),
		...(result?.stored ? { stored: result.stored } : {}),
	};
}
