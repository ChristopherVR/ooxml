import { describe, expect, it } from 'vitest';

import { cssPaint } from './css-paint';
import { parseVmlColor, withoutPaletteIndex } from './vml-color';

describe('the palette index behind a VML colour', () => {
	it.each([
		['#4472c4 [3204]', '#4472c4'],
		['#4472C4 [3204]', '#4472c4'],
		['#fc0 [10]', '#ffcc00'],
		['black [3213]', '#000000'],
		['window [65]', '#ffffff'],
		['rgb(1, 2, 3) [7] ', '#010203'],
	])('is left out of %s', (raw, color) => {
		expect(parseVmlColor(raw)).toBe(color);
		expect(cssPaint(parseVmlColor(raw))).toBe(color);
	});

	it('is only a number in brackets at the end', () => {
		expect(withoutPaletteIndex('  red ')).toBe('red');
		expect(withoutPaletteIndex('red [a]')).toBe('red [a]');
		expect(withoutPaletteIndex('[1] red')).toBe('[1] red');
		expect(withoutPaletteIndex('red [1] [2]')).toBe('red [1]');
		expect(withoutPaletteIndex(']')).toBe(']');
	});
});
