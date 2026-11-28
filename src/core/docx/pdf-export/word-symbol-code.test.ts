// The code Word writes for a character a symbol font does not map, against Word 16's PDFs (#430).
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { wordSymbolCode } from './word-symbol-code';

const measured = JSON.parse(
	readFileSync(
		new URL('./__fixtures__/word-symbols/wingdings-codes.json', import.meta.url),
		'utf8',
	),
) as { blocks: Record<string, string> };

/** Wingdings maps every code U+F020..U+F0FF but U+F07F, which shows its missing-glyph box. */
const shown = (code: number | undefined) =>
	code === undefined || code === 0xf07f ? '--' : (code & 0xff).toString(16).toUpperCase();

describe('wordSymbolCode', () => {
	it("gives the code Word wrote for every character of Word's Wingdings sweep", () => {
		let compared = 0;
		const wrong: string[] = [];
		for (const [block, codes] of Object.entries(measured.blocks)) {
			for (let low = 0; low < 256; low++) {
				const expected = codes.slice(low * 2, low * 2 + 2);
				if (expected === '..') continue;
				const code = parseInt(block, 16) * 256 + low;
				compared++;
				const got = shown(wordSymbolCode(code)).padStart(2, '0');
				if (got !== expected) wrong.push(`U+${code.toString(16)}: Word ${expected}, here ${got}`);
			}
		}
		expect(compared).toBeGreaterThan(8000);
		expect(wrong).toEqual([]);
	});

	it('writes the issue characters as Word does', () => {
		// U+2B9A has no code page: its low byte (Wingdings 0x9A). U+0141 is 0xA3 in windows-1250.
		expect(wordSymbolCode(0x2b9a)).toBe(0xf09a);
		expect(wordSymbolCode(0x0141)).toBe(0xf0a3);
		expect(wordSymbolCode(0x20ac)).toBe(0xf080);
		// A control low byte is a space; emoji and combining marks keep the character (the box).
		expect(wordSymbolCode(0x2701)).toBe(0xf020);
		expect(wordSymbolCode(0x2702)).toBeUndefined();
		expect(wordSymbolCode(0x0302)).toBeUndefined();
		// Outside the ranges measured (beyond the BMP, a CJK ideograph) nothing is claimed.
		expect(wordSymbolCode(0x1f4c2)).toBeUndefined();
		expect(wordSymbolCode(0x4e2d)).toBeUndefined();
	});
});
