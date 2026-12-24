import type { SnapshotMergeOptions, SnapshotMergeResult } from '../../opc/merge-snapshots';

/**
 * Reconciles saved XLSX files entry by entry against the version both started from
 * (`./merge-snapshots`). The three-way merge code loads on first use, so a live session does not
 * download it.
 */
export async function mergeWorkbookSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options?: SnapshotMergeOptions,
): Promise<SnapshotMergeResult> {
	return (await import('./merge-snapshots')).mergeWorkbookSnapshots(base, local, remote, options);
}
