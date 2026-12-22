import { expect, it } from 'vitest';
import { blockCopiesOf, rememberBlockCopies } from './block-copies';
import { rememberMergeMedia, withMergeMedia } from './merge-media';
import { carryMergeRecords } from './merge-records';
import { createDocument } from './model';

it('gives a changed copy of a merged document what the merge noted for the writer', () => {
	const merged = createDocument();
	const copies = new Map([['p2', { sourceId: 'p1', rekey: (id: string) => id }]]);
	const picture = { contentType: 'image/png', bytes: new Uint8Array([1]) };
	rememberBlockCopies(merged, copies);
	rememberMergeMedia(createDocument(), merged, new Map([['word/media/a.png', picture]]));
	const copy = { ...merged };
	expect(blockCopiesOf(copy)).toBeUndefined();
	carryMergeRecords(merged, copy);
	expect(blockCopiesOf(copy)).toBe(copies);
	expect([...withMergeMedia(copy)!]).toEqual([['word/media/a.png', picture]]);
	const other = createDocument();
	carryMergeRecords(createDocument(), other);
	expect(blockCopiesOf(other)).toBeUndefined();
	expect(withMergeMedia(other)).toBeUndefined();
});
