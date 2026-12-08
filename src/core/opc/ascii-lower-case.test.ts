import { describe, expect, it } from 'vitest';

import { asciiLowerCase } from './ascii-lower-case';
import { asciiLowerCase as exportedAsciiLowerCase } from './part-names';

describe('OPC ASCII folding', () => {
	it('keeps the existing exported function and preserves every non-ASCII UTF-16 unit', () => {
		expect(exportedAsciiLowerCase).toBe(asciiLowerCase);
		const input = Array.from({ length: 0x10000 }, (_, code) => String.fromCharCode(code)).join('');
		expect(asciiLowerCase(input)).toBe(input.replace(/[A-Z]/g, (value) => value.toLowerCase()));
	});

	it('does not decode percent escapes, fold non-ASCII, or change paired or unpaired surrogates', () => {
		expect(asciiLowerCase('ÉZ%2F/𝄞\ud834Q\udc00%20DOC.XML')).toBe('Éz%2f/𝄞\ud834q\udc00%20doc.xml');
		expect(asciiLowerCase('')).toBe('');
		expect(asciiLowerCase('É𝄞\ud800')).toBe('É𝄞\ud800');
	});
});
