import { mergePackages } from '../opc/merge-packages';
import type { SnapshotMergeOptions, SnapshotMergeResult } from '../opc/merge-snapshots';
import { wordFormat } from './merge-format';

/**
 * Three-way merge of independent edits to native DOCX snapshots with a common base. This reads
 * source XML rather than reconstructing a document model, so unsupported one-sided parts survive.
 * Relationships, notes, comments and lists get ids of their own where both versions used one.
 * What overlaps is listed in an unresolved result, each place in the smallest unit that leads to a
 * valid file: a paragraph, a run of them that one version split or moved, a drawing with its chart,
 * the macros, or in the end the whole document. Pass `choices` for all of them to settle it.
 * This does not synthesize the Yjs operation history absent from independently saved packages.
 */
export function mergeDocxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	return mergePackages([base, local, remote], wordFormat, options);
}
