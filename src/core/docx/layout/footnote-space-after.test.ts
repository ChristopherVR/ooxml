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

/** Two such paragraphs: the first's space after separates them, the second's ends the note. */
function twoParagraphs(widowControl = false): LayoutFootnoteBox {
	const control = widowControl ? { widowControl: true as const } : {};
	const first = { ...note().paragraphs[0]!, blockId: 'a', ...control };
	const second = { ...note().paragraphs[0]!, blockId: 'b', yPx: 30, ...control };
	return { id: '2', yPx: 0, heightPx: 60, paragraphs: [first, second] };
}

// Word 16 fits a note's last line only with its paragraph's space after, and moves the line to the
// next page when it does not (docx/__fixtures__/footnote-space-after/word-probe.json).
describe('space after the last footnote paragraph', () => {
	it('moves the last line on when its space after does not fit, as Word does', () => {
		const split = splitNote(note(), 25);
		expect(split.before?.heightPx).toBe(10);
		expect(split.before?.paragraphs[0]?.lines).toHaveLength(1);
		expect(split.after?.continued).toBe(true);
		expect(split.after?.heightPx).toBe(20);
	});

	it('keeps the note whole when the budget holds the space after', () => {
		const split = splitNote(note(), 30);
		expect(split.after).toBeUndefined();
		expect(split.before?.heightPx).toBe(30);
	});

	it('only counts the space after that ends the note', () => {
		// The first paragraph's space after is not needed to place its last line.
		const split = splitNote(twoParagraphs(), 25);
		expect(split.before?.paragraphs.map((paragraph) => paragraph.lines.length)).toEqual([2]);
		expect(split.before?.heightPx).toBe(20);
	});

	it('never returns a fragment taller than its budget, and loses nothing', () => {
		const notes = [note, () => twoParagraphs(), () => twoParagraphs(true)];
		for (const make of notes)
			for (let budget = 0; budget <= 70; budget += 0.5)
				for (const controlWidows of [true, false]) {
					const split = splitNote(make(), budget, controlWidows);
					if (split.before) expect(split.before.heightPx).toBeLessThanOrEqual(budget + 1e-6);
					// A note that is not continued is placed whole, with all of its space after.
					if (!split.after) expect(split.before?.heightPx).toBe(make().heightPx);
				}
	});

	it('counts in the minimal balanced note area (Word keeps it above the bottom margin)', () => {
		const packed = balancedFootnotes([note()], [{ xPx: 0, widthPx: 100 }], 1000, (n) => n);
		expect(packed.remaining).toHaveLength(0);
		expect(packed.heightPx).toBe(30);
		expect(packed.placed[0]?.heightPx).toBe(30);
	});

	it('continues the last line rather than overflow a balanced area that cannot hold it', () => {
		const packed = balancedFootnotes([note()], [{ xPx: 0, widthPx: 100 }], 25, (n) => n);
		expect(packed.heightPx).toBeLessThanOrEqual(25);
		for (const placed of packed.placed)
			expect(placed.yPx + placed.heightPx).toBeLessThanOrEqual(25 + 1e-6);
		expect(packed.remaining).toHaveLength(1);
	});

	it('still splits a note whose last line does not fit', () => {
		const split = splitNote(note(), 15);
		expect(split.before?.heightPx).toBe(10);
		expect(split.after?.continued).toBe(true);
	});
});
