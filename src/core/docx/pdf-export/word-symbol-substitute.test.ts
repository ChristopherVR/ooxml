// The symbol font Word 16 draws a symbol font it lacks with, by PANOSE (#734). Each expectation is
// a choice measured in Word's PDF of a w:sym in a made-up font listed with charset 02.
import { describe, expect, it } from 'vitest';
import { wordSymbolSubstitute } from './word-symbol-substitute';

describe('wordSymbolSubstitute', () => {
	it('takes Wingdings without a PANOSE, and Symbol for a roman font', () => {
		expect(wordSymbolSubstitute()).toBe('Wingdings');
		expect(wordSymbolSubstitute(undefined, 'swiss')).toBe('Wingdings');
		expect(wordSymbolSubstitute('00000000000000000000', 'decorative')).toBe('Wingdings');
		expect(wordSymbolSubstitute('0502010201050707070', 'decorative')).toBe('Wingdings');
		expect(wordSymbolSubstitute(undefined, 'roman')).toBe('Symbol');
		expect(wordSymbolSubstitute('00000000000000000000', 'roman')).toBe('Symbol');
	});

	it('takes no symbol font for a PANOSE that is not a valid symbol one', () => {
		for (const panose of [
			'020b0604020202020204',
			'02020603050405020304',
			'01000000000000000000',
			'00050102010706020507',
			'050d0000000000000000',
			'05000000000000000a00',
			'05000004000000000000',
		])
			expect(wordSymbolSubstitute(panose, 'decorative'), panose).toBeUndefined();
	});

	it('chooses by the kind digit when the others are zero', () => {
		const kinds = ['Symbol', 'Symbol', 'Wingdings 2', 'Webdings', 'Wingdings 3'];
		for (const [kind, name] of kinds.entries())
			expect(wordSymbolSubstitute(`050${kind}0000000000000000`)).toBe(name);
		for (let kind = 5; kind <= 12; kind++)
			expect(wordSymbolSubstitute(`05${kind.toString(16).padStart(2, '0')}0000000000000000`)).toBe(
				'Symbol',
			);
	});

	it('weighs the other digits against the kind', () => {
		// Each candidate's own PANOSE selects it, except Wingdings' (all "any") and Bookshelf's.
		expect(wordSymbolSubstitute('05050102010706020507')).toBe('Symbol');
		expect(wordSymbolSubstitute('05020102010507070707')).toBe('Wingdings 2');
		expect(wordSymbolSubstitute('05040102010807070707')).toBe('Wingdings 3');
		expect(wordSymbolSubstitute('05030102010509060703')).toBe('Webdings');
		expect(wordSymbolSubstitute('05050102010205020202')).toBe('MT Extra');
		expect(wordSymbolSubstitute('05000000000000000000')).toBe('Symbol');
		expect(wordSymbolSubstitute('05010101010101010101')).toBe('Symbol');
		// A PANOSE like ZapfDingbats', and mixtures.
		expect(wordSymbolSubstitute('05020102010704020609')).toBe('Wingdings 2');
		expect(wordSymbolSubstitute('05000102010507070707')).toBe('Wingdings 2');
		expect(wordSymbolSubstitute('05060102010509060703')).toBe('Webdings');
		expect(wordSymbolSubstitute('05020102010706020507')).toBe('Symbol');
		expect(wordSymbolSubstitute('05030102010706020507')).toBe('Wingdings 3');
		expect(wordSymbolSubstitute('05050102010200000000')).toBe('Symbol');
		expect(wordSymbolSubstitute('05050000000205020202')).toBe('MT Extra');
		// The eighth digit from 1 to 9, the others zero.
		const eighth = ['Symbol', 'Symbol', 'Webdings', 'Webdings', 'Webdings', 'Webdings'];
		for (const [at, name] of [...eighth, 'Wingdings 2', 'Wingdings 2', 'Webdings'].entries())
			expect(wordSymbolSubstitute(`050000000000000${at + 1}0000`), name).toBe(name);
	});
});
