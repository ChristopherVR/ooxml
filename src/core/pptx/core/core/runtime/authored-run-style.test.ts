import { expect, it } from 'vitest';
import { hasFormattingOfItsOwn } from './authored-run-style';
import type { TextSegment } from '../../types';

it('retains an explicit uniform run edit only while the run text matches the shape text', () => {
	const segments: TextSegment[] = [
		{ text: 'A', style: { bold: false, authoredRunStyle: { bold: false }, inheritedRunStyle: {} } },
		{ text: 'B', style: { bold: false, authoredRunStyle: { bold: true }, inheritedRunStyle: {} } },
	];
	expect(hasFormattingOfItsOwn('AB', segments, undefined)).toBe(true);
	expect(hasFormattingOfItsOwn('Updated', segments, undefined)).toBe(false);
});

it('leaves matching, inherited, unedited and paragraph-only formatting on the normal save path', () => {
	const segments: TextSegment[] = [
		{ text: 'A', style: { fontSize: 24, bold: true } },
		{
			text: 'B',
			style: {
				fontSize: 24,
				bold: true,
				italic: false,
				align: 'center',
				authoredRunStyle: { italic: false, align: 'left' },
				inheritedRunStyle: { fontSize: 24, bold: true },
			},
		},
	];
	expect(hasFormattingOfItsOwn('AB', segments, { fontSize: 24, bold: true })).toBe(false);
	// The same runs in a box that says less hold what it would lose.
	expect(hasFormattingOfItsOwn('AB', segments, { fontSize: 24 })).toBe(true);
	expect(hasFormattingOfItsOwn('', undefined, undefined)).toBe(false);
});

it('skips segments that carry no style, as editor-made runs can', () => {
	// The slide-background fill browser test saved a deck with such a run and crashed here.
	const segments = [{ text: 'A' }, { text: 'B', style: {} }] as unknown as TextSegment[];
	expect(hasFormattingOfItsOwn('AB', segments, undefined)).toBe(false);
});
