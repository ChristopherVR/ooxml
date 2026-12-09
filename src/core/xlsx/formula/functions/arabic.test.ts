import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, calc, E, engine, get } from '../test-helpers';

it.each([256, 300])('returns #VALUE! for %i Roman numeral characters', (length) => {
	expect(calc(`ARABIC("${'M'.repeat(length)}")`)).toEqual(E.VALUE);
});

it('converts the largest documented value and preserves ordinary Roman syntax', () => {
	expect(calc(`ARABIC("${'M'.repeat(255)}")`)).toBe(255_000);
	expect(calc('ARABIC("MCMXCIV")')).toBe(1994);
	expect(calc('ARABIC("  -mmxi  ")')).toBe(-2011);
	expect(calc('ARABIC("")')).toBe(0);
	expect(calc('ARABIC("ordinary text")')).toEqual(E.VALUE);
	expect(calc('ARABIC(1/0)')).toEqual(E.DIV0);
});

it('saves the documented limit error from a referenced cell and recalculates it after reopening', async () => {
	const workbook = book({
		A1: 'M'.repeat(255),
		A2: 'M'.repeat(256),
		B1: '=ARABIC(A1)',
		B2: '=ARABIC(A2)',
	});
	engine(workbook).recalculateAll();
	expect(get(workbook, 'B1')).toBe(255_000);
	expect(get(workbook, 'B2')).toEqual(E.VALUE);

	const bytes = await saveXlsx(workbook);
	const archive = await JSZip.loadAsync(bytes);
	const sheet = await archive.file('xl/worksheets/sheet1.xml')!.async('string');
	expect(sheet).toMatch(/<c\b(?=[^>]*\br="B2")(?=[^>]*\bt="e")[^>]*>.*?<v>#VALUE!<\/v><\/c>/s);
	const reopened = await loadXlsx(bytes);
	expect(get(reopened, 'B1')).toBe(255_000);
	expect(get(reopened, 'B2')).toEqual(E.VALUE);
	engine(reopened).recalculateAll();
	expect(get(reopened, 'B1')).toBe(255_000);
	expect(get(reopened, 'B2')).toEqual(E.VALUE);
});
