import { describe, expect, it } from 'vitest';
import { balancedFootnotes } from './footnote-columns';
import { splitNote } from './footnote-split';
import type { LayoutFootnoteBox } from './result';

/** One two-line note paragraph whose last line carries 10px of space after (20px of lines). */
function note(): LayoutFootnoteBox {
	const paragraph = {
		kind: 'paragraph' as const,
		blockId: 'n1',
		yPx: 0,
		heightPx: 20,
		lines: [
			{ yPx: 0, heightPx: 10, fragments: [], sourceStart: 0, sourceEnd: 1 },
			{ yPx: 10, heightPx: 10, fragments: [], sourceStart: 1, sourceEnd: 2, spaceAfterPx: 10 },
		],
	};
	return { id: '1', yPx: 0, heightPx: 30, paragraphs: [paragraph], blocks: [paragraph] };
}

describe('space after the last footnote paragraph', () => {
	it('stays with a note whose lines all fit', () => {
		const split = splitNote(note(), 25);
		expect(split.after).toBeUndefined();
		expect(split.before?.heightPx).toBe(30);
	});

	it('counts in the minimal balanced note area (Word keeps it above the bottom margin)', () => {
		const packed = balancedFootnotes([note()], [{ xPx: 0, widthPx: 100 }], 1000, (n) => n);
		expect(packed.remaining).toHaveLength(0);
		expect(packed.heightPx).toBe(30);
	});

	it('still splits a note whose last line does not fit', () => {
		const split = splitNote(note(), 15);
		expect(split.before?.heightPx).toBe(10);
		expect(split.after?.continued).toBe(true);
	});
});
