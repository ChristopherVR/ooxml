import { describe, expect, it } from 'vitest';
import type { NumberingCatalog, NumberingLevelDefinition } from './numbering-model';
import {
	formatListNumber,
	loadListNumberFormats,
	prepareListNumberFormats,
} from './numbering-list-format';

const catalog = (
	numFmt: NumberingLevelDefinition['numFmt'],
	numFmtFormat?: string,
): NumberingCatalog => ({
	abstractNums: {
		'0': {
			id: '0',
			levels: {
				0: {
					level: 0,
					start: 1,
					numFmt,
					lvlText: '%1.',
					...(numFmtFormat ? { numFmtFormat } : {}),
				},
			},
		},
	},
	nums: { '1': { id: '1', abstractNumId: '0' } },
	pictureBullets: {},
	warnings: [],
});

describe('list number formats', () => {
	it('draws the Western formats without loading anything', () => {
		expect(formatListNumber('upperLetter', 28)).toBe('BB');
		expect(formatListNumber('lowerRoman', 1999)).toBe('mcmxcix');
		expect(formatListNumber('cardinalText', 21)).toBe('Twenty-one');
		expect(formatListNumber('custom', 7, '001, 002, 003, ...')).toBe('007');
		expect(formatListNumber('custom', 7, '')).toBe('');
	});

	it('loads the other formats only for a catalog that uses one', async () => {
		expect(prepareListNumberFormats(catalog('decimal'))).toBeUndefined();
		expect(prepareListNumberFormats(catalog('custom', '0001, 0002, 0003, ...'))).toBeUndefined();
		const pending = prepareListNumberFormats(catalog('hebrew1'));
		if (pending) await pending;
		await loadListNumberFormats();
		expect(formatListNumber('hebrew1', 15)).toBe('טו');
		expect(prepareListNumberFormats(catalog('hebrew1'))).toBeUndefined();
	});
});
