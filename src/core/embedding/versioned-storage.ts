import type { MergeChoices, MergeOverlap } from '../text/merge-overlap';
import type {
	DocumentLiveConnection,
	DocumentSaveMeta,
	DocumentSaveProgress,
	DocumentStorage,
} from './storage';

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
	/** Optional: follows the file for {@link StorageSessionOptions.live}. Returns how to stop. */
	watch?(file: F, watcher: StorageWatcher): () => void;
}
/** What a provider's `watch` drives. */
export interface StorageWatcher {
	/**
	 * Call whenever the file may have changed: the session then compares revisions. It rejects when
	 * the service could not be asked, so the provider can wait longer before the next time.
	 */
	check(): Promise<void>;
	connection(connection: DocumentLiveConnection): void;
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
	/**
	 * Offer the changes of others while the file is open (`storage.live`), with a provider that has
	 * `watch`, `latest` and `sameContent`. Default false: it sends requests of its own.
	 */
	live?: boolean;
	/**
	 * What an earlier session tried to save without hearing back: when the newest version turns out
	 * to be these bytes, it is that save and not the edit of somebody else.
	 */
	unanswered?: Uint8Array;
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
	/** Resolves once everything asked for so far is done, a version just `shown` included. */
	idle(): Promise<void>;
}
