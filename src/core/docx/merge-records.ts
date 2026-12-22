import { blockCopiesOf, rememberBlockCopies } from './block-copies';
import { keepMergeMedia } from './merge-media';
import type { DocumentModel } from './model';

/**
 * Lets `to`, a changed copy of the merged document `from`, be saved like it. A merge notes for the
 * writer which blocks it copied and the pictures it added; the note goes by the model object.
 */
export function carryMergeRecords(from: DocumentModel, to: DocumentModel): void {
	if (from === to) return;
	const copies = blockCopiesOf(from);
	if (copies) rememberBlockCopies(to, copies);
	keepMergeMedia(from, to);
}
