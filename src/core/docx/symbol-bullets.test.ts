import { describe, expect, it } from 'vitest';
import { symbolCharToUnicode } from '../text/symbol-fonts';
import { displayListLabel, symbolBulletWidthEm, symbolBullets } from './symbol-bullets';

describe('symbol bullet tables', () => {
	it.each(['Symbol', 'Wingdings'])('agree with the shared %s glyph table', (font) => {
		const table = symbolBullets(font)!;
		expect(table.size).toBeGreaterThan(10);
		for (const [byte, picture] of table) {
			const shared = symbolCharToUnicode(font, String.fromCharCode(0xf000 + byte));
			// Word names Wingdings F0FC U+2713 where the shared (PowerPoint) table has U+2714.
			if (font === 'Wingdings' && byte === 0xfc) expect(shared).toBe('✔');
			else expect([byte, picture]).toEqual([byte, shared]);
		}
	});
});

describe('displayListLabel', () => {
	it('draws a label that is only a soft hyphen as a hyphen (#433)', () => {
		expect(displayListLabel('­', 'Courier New')).toBe('-');
		expect(displayListLabel('a­b', 'Courier New')).toBe('a­b');
	});
});

describe('symbolBulletWidthEm', () => {
	it("gives Symbol's bullets the widths of Word's PDFs, as code or picture", () => {
		expect(symbolBulletWidthEm('\u2022', 'Symbol')).toBeCloseTo(0.46, 3);
		expect(symbolBulletWidthEm('\uf0b7', 'Symbol')).toBeCloseTo(0.46, 3);
		expect(symbolBulletWidthEm('\u2212', 'Symbol')).toBeCloseTo(0.549, 3);
		expect(symbolBulletWidthEm('\u2192 ', 'symbol')).toBeCloseTo(0.986 + 0.25, 3);
	});

	it('leaves other fonts and characters to the measurer', () => {
		expect(symbolBulletWidthEm('\u2022', 'Calibri')).toBeUndefined();
		expect(symbolBulletWidthEm('\u2022a', 'Symbol')).toBeUndefined();
		expect(symbolBulletWidthEm('', 'Symbol')).toBeUndefined();
	});
});
