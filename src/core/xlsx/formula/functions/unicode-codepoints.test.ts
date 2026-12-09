import { describe, expect, it } from 'vitest';
import { calc, E } from '../test-helpers';

describe('Unicode code point conversion', () => {
	// Microsoft Support: UNICHAR returns #N/A for partial surrogates, whereas
	// out-of-range values (including zero) return #VALUE!.
	it.each([0xd800, 0xdbff, 0xdc00, 0xdfff])('rejects lone surrogate code point %i', (code) => {
		expect(calc(`UNICHAR(${code})`)).toEqual(E.NA);
	});

	it.each([0, -1, 0x110000])('rejects out-of-range code point %i', (code) => {
		expect(calc(`UNICHAR(${code})`)).toEqual(E.VALUE);
	});

	it.each([0xd7ff, 0xe000, 0x10000, 0x1f600])('round-trips valid code point %i', (code) => {
		expect(calc(`UNICODE(UNICHAR(${code}))`)).toBe(code);
	});

	// A legacy UTF-16 slice can leave either half of a supplementary character.
	it.each([1, 2])('rejects a partial surrogate at UTF-16 position %i', (position) => {
		expect(calc(`UNICODE(MID("😀",${position},1))`)).toEqual(E.VALUE);
	});

	it('reads a valid leading supplementary character and preserves input errors', () => {
		expect(calc('UNICODE("😀x")')).toBe(0x1f600);
		expect(calc('UNICODE("")')).toEqual(E.VALUE);
		expect(calc('UNICODE(1/0)')).toEqual(E.DIV0);
		expect(calc('UNICHAR(1/0)')).toEqual(E.DIV0);
	});
});
