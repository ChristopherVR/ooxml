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

	it('resolves the text beside an embedding by its direction, not as beside a neutral', () => {
		expect(shown('abc \u202b12 34\u202c')).toBe('abc 34 12');
		expect(shown('ABC \u202bx\u202c d')).toBe('x CBA d');
		expect(shown('ABC \u2067x\u2069 d')).toBe('CBA x d');
		// An end without a start is no character of the text.
		expect(shown('ABC\u202c 1,2')).toBe('1,2 CBA');
	});

	it('takes the classes that scripts share from the Unicode data', () => {
		// Tatweel, the Arabic question mark and semicolon are Arabic letters to the algorithm.
		expect([...bidiLevels('a \u0645\u0640\u0645\u061f\u061b b', 'ltr')]).toEqual([
			0, 0, 1, 1, 1, 1, 1, 0, 0,
		]);
		const level = (char: string, base: 'ltr' | 'rtl' = 'rtl') =>
			bidiLevels(`\u05d0${char}\u05d0`, base)[1];
		for (const right of ['\u05be', '\u07fe', '\u{10800}', '\u{1e800}', '\u060b'])
			expect(level(right)).toBe(1);
		// Numbers: superscript, full-width, Arabic with its marks and signs, Hanifi Rohingya.
		for (const number of ['\u00b2', '\uff11', '\u0661', '\u066b', '\u0600', '\u06dd', '\u{10d30}'])
			expect(level(number)).toBe(2);
		// Letters and signs that read from the left, against neutral ones.
		for (const left of ['\u0964', '\u24d0', '\u3358']) expect(level(left)).toBe(2);
		for (const neutral of ['\u2460', '\u00bd', '\u060e', '\u2e80']) expect(level(neutral)).toBe(1);
		// Signs of a number, full width too.
		expect(shown('ABC 5\uff05 DEF', 'rtl')).toBe('FED 5\uff05 CBA');
		expect(shown('ABC 1\uff0c2 DEF', 'rtl')).toBe('FED 1\uff0c2 CBA');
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

describe('needsBidi', () => {
	it('finds right-to-left letters outside the first plane', () => {
		expect(needsBidi('a \u{10d00}')).toBe(true);
		expect(needsBidi('a \u{1e900}')).toBe(true);
		expect(needsBidi('a \u{1f600}')).toBe(false);
	});
});
