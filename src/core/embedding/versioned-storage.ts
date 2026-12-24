import type { MergeChoices, MergeOverlap } from '../text/merge-overlap';
import type { DocumentSaveMeta, DocumentSaveProgress, DocumentStorage } from './storage';

export type {
	MergeChoices,
	MergeOverlap,
	MergeOverlapStep,
	MergePreview,
	MergeSide,
} from '../text/merge-overlap';

/** Minimal metadata shared by editors. Provider identity and revision fields remain host-owned. */
export interface VersionedFile {
	name: string;
	kind: string;
}
export interface StorageRequestOptions {
	signal?: AbortSignal;
	/** Save progress for the host's status (see `DocumentSaveMeta.onProgress`). */
	onSaveProgress?: (progress: DocumentSaveProgress) => void;
}
export interface StorageSaveOptions extends StorageRequestOptions {
	/**
	 * The version to take at each overlap of the last conflict, by its id. The merge starts again
	 * from the opened file and the newest stored one, so a choice for an overlap that has changed
	 * meanwhile is not used, and the save asks again.
	 */
	choices?: MergeChoices;
}
export interface StoredDocument<F extends VersionedFile = VersionedFile> {
	file: F;
	bytes: Uint8Array;
}
/** A save MUST compare the supplied revision atomically and reject stale revisions. */
export interface VersionedStorageProvider<F extends VersionedFile> {
	read(file: F, options?: StorageRequestOptions): Promise<StoredDocument<F>>;
	save(file: F, bytes: Uint8Array, options?: StorageRequestOptions): Promise<F>;
	isConflict(error: unknown): boolean;
	/**
	 * Optional pair: the current revision without its bytes, and whether its content is the same as
	 * a known revision's. A save that met a metadata-only change (the service touched the file
	 * after the last upload) then retries with the new revision instead of downloading the file.
	 */
	latest?(file: F, options?: StorageRequestOptions): Promise<F>;
	sameContent?(known: F, current: F): boolean;
	saveCopy?(
		file: F,
		bytes: Uint8Array,
		name?: string,
		options?: StorageRequestOptions,
	): Promise<StoredDocument<F>>;
}
export interface StorageConflict<F extends VersionedFile = VersionedFile> {
	base: StoredDocument<F>;
	local: Uint8Array;
	remote: StoredDocument<F>;
	issues?: readonly string[];
	/**
	 * Every place that needs a decision, when a version can be chosen for each of them: save again
	 * with `choices`. Absent when only a whole file can be chosen.
	 */
	overlaps?: readonly MergeOverlap[];
}
export interface StorageMergeInput<
	F extends VersionedFile = VersionedFile,
> extends StorageConflict<F> {
	kind: F['kind'];
	/** Pass these on to the format's merger. */
	choices?: MergeChoices;
	signal?: AbortSignal;
}
export type StorageMergeResult =
	| { status: 'merged'; bytes: Uint8Array }
	| {
			status: 'unresolved';
			issues: readonly string[];
			overlaps?: readonly MergeOverlap[];
	  };
export type StorageMerger<F extends VersionedFile = VersionedFile> = (
	input: StorageMergeInput<F>,
) => StorageMergeResult | Promise<StorageMergeResult>;
export class StorageConflictError<F extends VersionedFile = VersionedFile> extends Error {
	constructor(public readonly conflict: StorageConflict<F>) {
		super(
			'The changes could not be combined automatically. Your edits are retained for resolution.',
		);
		this.name = 'StorageConflictError';
	}
}
/**
 * The conflict of a rejected save, or undefined for any other failure. It is recognised by shape, so
 * a host's own error class, another copy of this library and another window's bytes work too.
 */
export function storageConflictOf(error: unknown): StorageConflict | undefined {
	const conflict = (error as { conflict?: Partial<StorageConflict> } | null | undefined)?.conflict;
	const isStored = (value?: Partial<StoredDocument>) =>
		ArrayBuffer.isView(value?.bytes) && typeof value?.file?.name === 'string';
	return isStored(conflict?.base) &&
		isStored(conflict?.remote) &&
		ArrayBuffer.isView(conflict?.local)
		? (conflict as StorageConflict)
		: undefined;
}
export interface StorageSessionOptions<F extends VersionedFile> {
	/**
	 * Without one, a save through `storage` uses the merger of the editor that saves
	 * (`DocumentSaveMeta.merge`). `false`: never merge, every newer version is a conflict.
	 */
	merge?: StorageMerger<F> | false;
	/** Default 3 with a merger, 1 without. Integer from 1 to 10. */
	maxMergeAttempts?: number;
	/** Override for host-specific error types. The snapshot remains available on the session. */
	conflictError?: (conflict: StorageConflict<F>) => Error;
	/** Reject a format conversion or other invalid editor save before any provider write. */
	validateSave?: (meta: DocumentSaveMeta, file: Readonly<F>) => void;
	/** Override when file metadata contains nested mutable values. Defaults to structuredClone. */
	cloneFile?: (file: F) => F;
}
export interface StorageSessionSnapshot<F extends VersionedFile> {
	file: F;
	baseBytes: Uint8Array;
	conflict: StorageConflict<F> | null;
}
export interface StorageSession<F extends VersionedFile> {
	getSnapshot(): StorageSessionSnapshot<F>;
	save(bytes: Uint8Array, options?: StorageSaveOptions): Promise<F>;
	reload(options?: StorageRequestOptions): Promise<StoredDocument<F>>;
	/** Rejects if the provider does not implement saveCopy. */
	saveCopy(
		bytes?: Uint8Array,
		name?: string,
		options?: StorageRequestOptions,
	): Promise<StoredDocument<F>>;
	storage: DocumentStorage;
}
