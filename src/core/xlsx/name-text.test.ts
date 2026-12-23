import { describe, expect, it } from 'vitest';
import { looksLikeReference } from './address';
import { isNameText } from './name-text';

describe('the text of a defined name', () => {
	it.each([
		'Total',
		'_x',
		'\\a',
		'Größe',
		'売上',
		'Slicer_Region.1',
		'_xlnm.Print_Area',
		'XFE1',
		'a?',
	])('accepts %s', (name) => expect(isNameText(name)).toBe(true));

	it.each([
		'',
		'1a',
		'.a',
		'?a',
		'a b',
		'a\u00a0b',
		'a\u3000b',
		'a-b',
		'a"b',
		'a<b',
		'A1',
		'xfd1048576',
		'R',
		'c',
		'R1C1',
		'rc',
		'R2C',
		'a\u0001',
		'a\ufffe',
		'a\uffff',
		'a\ud800',
		'a'.repeat(256),
		5,
	])('refuses %j', (name) => expect(isNameText(name)).toBe(false));

	it('reads a name of a cell in either reference style', () => {
		expect(['B2', 'r10c3', 'C'].every(looksLikeReference)).toBe(true);
		expect(['B', 'Rate', 'A_1', 'ABCD1'].some(looksLikeReference)).toBe(false);
	});
});
