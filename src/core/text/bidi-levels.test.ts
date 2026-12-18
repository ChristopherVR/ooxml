import { describe, expect, it } from 'vitest';
import { bidiVisualOrder } from './bidi';
import { bidiLevels, firstStrongDirection } from './bidi-levels';
import { needsBidi, withoutBidiControls } from './bidi-scan';

/** `text` as a reader sees it, left to right, with upper case standing for Hebrew. */
function shown(text: string, base: 'ltr' | 'rtl' = 'ltr'): string {
	const hebrew = text.replace(/[A-Z]/g, (char) =>
		String.fromCharCode(0x5d0 + char.charCodeAt(0) - 65),
	);
	const levels = bidiLevels(hebrew, base);
	return withoutBidiControls(
		bidiVisualOrder([...levels])
			.map((index) => text[index])
			.join(''),
	);
}

describe('bidiLevels', () => {
	it('orders right-to-left words inside a left-to-right line and the reverse', () => {
		expect(shown('the word ABC here')).toBe('the word CBA here');
		expect(shown('ABC abc DEF', 'rtl')).toBe('FED abc CBA');
		expect(shown('ABC DEF.', 'rtl')).toBe('.FED CBA');
		expect(shown('ABC DEF.')).toBe('FED CBA.');
	});

	it('keeps numbers readable with their separators, signs and currencies', () => {
		expect(shown('ABC 1,234.50 DEF', 'rtl')).toBe('FED 1,234.50 CBA');
		expect(shown('ABC $25 DEF', 'rtl')).toBe('FED $25 CBA');
		expect(shown('ABC 50% DEF', 'rtl')).toBe('FED 50% CBA');
		expect(shown('ABC 12/18/2026', 'rtl')).toBe('12/18/2026 CBA');
	});

	it('keeps a bracket pair with its content', () => {
		expect(shown('ABC abc (def) GHI', 'rtl')).toBe('IHG abc (def) CBA');
		expect(shown('a (b) ABC')).toBe('a (b) CBA');
	});

	it('follows isolates, embeddings and overrides', () => {
		expect(shown('a \u2067ABC 12\u2069 b')).toBe('a 12 CBA b');
		expect(shown('a \u2067b c\u2069 d')).toBe('a b c d');
		expect(shown('\u202eabc\u202c d')).toBe('cba d');
		expect(shown('ABC \u2066a, B\u2069 C', 'rtl')).toBe('C a, B CBA');
	});

	it('finds the first strong direction past digits and isolates', () => {
		expect(firstStrongDirection('12 \u05d0 a')).toBe('rtl');
		expect(firstStrongDirection('\u2067\u05d0\u2069 a')).toBe('ltr');
		expect(firstStrongDirection('12. -')).toBeUndefined();
		expect(needsBidi('caf\u00e9 \u4f60')).toBe(false);
	});

	it('stays linear on floods of controls and brackets', () => {
		const size = 40_000;
		for (const text of [
			'\u202b'.repeat(size) + '\u2069'.repeat(size),
			'\u2067'.repeat(size) + '\u05d0',
			'('.repeat(size) + ')'.repeat(size),
			'\u2067\u05d0\u2069('.repeat(size),
		])
			expect(bidiLevels(text, 'ltr')).toHaveLength(text.length);
	}, 5000);
});
