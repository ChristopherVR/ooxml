import { describe, expect, it } from 'vitest';
import { themeFontTarget } from './theme-model';

// Word 16 (Font.NameAscii/NameFarEast/NameBi of runs naming one theme token in all four
// rFonts slots): the face each slot shows, as `+Headings`, `+Headings Asian` or `+Headings CS`.
describe('theme font token targets', () => {
	it.each([
		['majorHAnsi', 'eastAsia', 'latin'],
		['majorHAnsi', 'cs', 'latin'],
		['majorAscii', 'ascii', 'latin'],
		['majorAscii', 'eastAsia', 'eastAsia'],
		['minorAscii', 'cs', 'complexScript'],
		['majorEastAsia', 'ascii', 'eastAsia'],
		['minorBidi', 'hAnsi', 'complexScript'],
	] as const)('reads %s in the %s slot as the %s face', (token, slot, target) => {
		expect(themeFontTarget(token, slot)).toBe(target);
	});
});
