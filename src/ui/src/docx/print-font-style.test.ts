import { describe, expect, it } from 'vitest';
import { usesSyntheticItalic } from './print-font-style';

const regular = { family: 'Garamond', weight: '400', style: 'normal' };
const bold = { ...regular, weight: '700' };
const italic = { ...regular, style: 'italic' };

describe('Print Layout face choice', () => {
	it('shears a supplied bold face when the requested bold italic face is absent', () => {
		expect(usesSyntheticItalic('Garamond', true, true, [regular, italic, bold])).toBe(true);
		expect(
			usesSyntheticItalic('Garamond', true, true, [
				regular,
				italic,
				bold,
				{
					...bold,
					style: 'italic',
				},
			]),
		).toBe(false);
		expect(usesSyntheticItalic('Garamond', true, true, [regular, italic])).toBe(false);
		expect(usesSyntheticItalic('Garamond', false, true, [regular, italic, bold])).toBe(false);
	});
});
