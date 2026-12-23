import type { SnapshotMergeOptions, SnapshotMergeResult } from '../opc/merge-snapshots';

/**
 * Reconciles independently saved Word files (`./merge-snapshots`, which documents what it merges).
 * The three-way merge code loads on first use, so opening a document does not download it.
 */
export async function mergeDocxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options?: SnapshotMergeOptions,
): Promise<SnapshotMergeResult> {
	return (await import('./merge-snapshots')).mergeDocxSnapshots(base, local, remote, options);
}
