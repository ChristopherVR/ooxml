import { expect, it } from 'vitest';
import { hasEditedCharacterFormatting } from './authored-run-style';
import type { TextSegment } from '../../types';

it('retains an explicit uniform run edit only while the run text matches the shape text', () => {
	const segments: TextSegment[] = [
		{ text: 'A', style: { bold: false, authoredRunStyle: { bold: false }, inheritedRunStyle: {} } },
		{ text: 'B', style: { bold: false, authoredRunStyle: { bold: true }, inheritedRunStyle: {} } },
	];
	expect(hasEditedCharacterFormatting('AB', segments)).toBe(true);
	expect(hasEditedCharacterFormatting('Updated', segments)).toBe(false);
});

it('leaves SDK, inherited, unedited and paragraph-only formatting on the normal save path', () => {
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
	expect(hasEditedCharacterFormatting('AB', segments)).toBe(false);
	expect(hasEditedCharacterFormatting('', undefined)).toBe(false);
});

it('skips segments that carry no style, as editor-made runs can', () => {
	// The slide-background fill browser test saved a deck with such a run and crashed here.
	const segments = [{ text: 'A' }, { text: 'B', style: {} }] as unknown as TextSegment[];
	expect(hasEditedCharacterFormatting('AB', segments)).toBe(false);
});
