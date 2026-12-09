import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, calc, E, engine, get } from '../test-helpers';

const MAX_INTEGER = 2 ** 48 - 1;

describe.each(['BITLSHIFT', 'BITRSHIFT'])('%s', (name) => {
	// Microsoft documents #NUM! for an integral shift amount outside [-53, 53].
	it.each([-100, -55, -54, 54, 55, 100])('rejects shift %i even for zero output', (shift) => {
		for (const input of [0, 1, MAX_INTEGER]) {
			expect(calc(`${name}(${input},${shift})`)).toEqual(E.NUM);
		}
	});

	it('still accepts an in-range shift by its maximum magnitude', () => {
		expect(calc(`${name}(0,53)`)).toBe(0);
		expect(calc(`${name}(0,-53)`)).toBe(0);
		expect(calc(`${name}(${MAX_INTEGER},0)`)).toBe(MAX_INTEGER);
	});

	it('preserves existing numeric and formula errors', () => {
		expect(calc(`${name}(1,"invalid")`)).toEqual(E.VALUE);
		expect(calc(`${name}(1,1/0)`)).toEqual(E.DIV0);
		expect(calc(`${name}(-1,0)`)).toEqual(E.NUM);
		expect(calc(`${name}(${2 ** 48},0)`)).toEqual(E.NUM);
	});
});

it('preserves ordinary recorded shifts and negative-shift direction', () => {
	expect(calc('BITLSHIFT(4,2)')).toBe(16);
	expect(calc('BITRSHIFT(13,2)')).toBe(3);
	expect(calc('BITLSHIFT(13,-2)')).toBe(3);
	expect(calc('BITRSHIFT(4,-2)')).toBe(16);
	expect(calc('BITRSHIFT(1,-53)')).toEqual(E.NUM);
	expect(calc('BITLSHIFT(1,53)')).toEqual(E.NUM);
});

it('saves an invalid referenced shift as a typed error and preserves it on reopen', async () => {
	const workbook = book({
		A1: 1,
		A2: 54,
		A3: -53,
		B1: '=BITRSHIFT(A1,A2)',
		B2: '=BITLSHIFT(A1,A3)',
	});
	engine(workbook).recalculateAll();
	expect(get(workbook, 'B1')).toEqual(E.NUM);
	expect(get(workbook, 'B2')).toBe(0);

	const bytes = await saveXlsx(workbook);
	const archive = await JSZip.loadAsync(bytes);
	const sheet = await archive.file('xl/worksheets/sheet1.xml')!.async('string');
	expect(sheet).toMatch(/<c\b(?=[^>]*\br="B1")(?=[^>]*\bt="e")[^>]*>.*?<v>#NUM!<\/v><\/c>/s);
	const reopened = await loadXlsx(bytes);
	expect(get(reopened, 'B1')).toEqual(E.NUM);
	expect(get(reopened, 'B2')).toBe(0);
	engine(reopened).recalculateAll();
	expect(get(reopened, 'B1')).toEqual(E.NUM);
});
