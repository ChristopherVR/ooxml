// What an editor (not the storage) needs to combine versions and to recognise a conflict. Kept apart
// from the session, so a page that only stores files does not load it.
import type {
	MergeChoices,
	StorageConflict,
	StorageMergeResult,
	StorageMerger,
	StoredDocument,
} from './versioned-storage';

/** A format's three-way merger of whole files, such as `mergeDocxSnapshots`. */
export type SnapshotMerger = (
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: { choices?: MergeChoices },
) => StorageMergeResult | Promise<StorageMergeResult>;

/** A storage merger over a format's, which `load` imports when two versions first need it. */
export function createLazyMerger(load: () => Promise<SnapshotMerger>): StorageMerger {
	return async ({ base, local, remote, choices, signal }) => {
		const merge = await load();
		signal?.throwIfAborted();
		return merge(base.bytes, local, remote.bytes, choices ? { choices } : {});
	};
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
