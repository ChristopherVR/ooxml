import type { SnapshotMergeOptions, SnapshotMergeResult } from '../opc/merge-snapshots';

/**
 * Merge independent edits to source-backed PPTX snapshots sharing a common base. Slides are the same
 * ones by their ids in the presentation, shapes by theirs on the slide; new slides of both versions
 * are kept. What overlaps is listed in an unresolved result, each place in the smallest unit that
 * leads to a valid file: a paragraph, a shape, a chart with its workbook, a slide, or in the end the
 * whole presentation. Pass `choices` for all of them to settle it.
 * This is snapshot reconciliation, not a replacement for a live collaboration operation log.
 * The code loads on first use: only a save over somebody else's version needs it.
 */
export async function mergePptxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	const [{ mergePackages }, { presentationFormat }] = await Promise.all([
		import('../opc/merge-packages'),
		import('./merge-format'),
	]);
	return mergePackages([base, local, remote], presentationFormat, options);
}
