import { describe, expect, it } from 'vitest';
import { correctCellInput, isProofableCellInput } from './input-proofing';

const proofing = { commonTypos: true, symbols: true };

describe('cell input proofing', () => {
	it('corrects only text tokens changed in this edit', () => {
		expect(correctCellInput('teh existing adn (c)', 'teh existing', proofing)).toBe(
			'teh existing and ©',
		);
		expect(correctCellInput('teh same adn', 'the same and', proofing)).toBe('the same and');
		expect(correctCellInput('TEH. (c).', '', proofing)).toBe('THE. ©.');
		expect(correctCellInput('https://sample.test/teh user@teh', '', proofing)).toBe(
			'https://sample.test/teh user@teh',
		);
	});

	it('honours each setting independently', () => {
		expect(correctCellInput('teh (c)', '', { commonTypos: true, symbols: false })).toBe('the (c)');
		expect(correctCellInput('teh (c)', '', { commonTypos: false, symbols: true })).toBe('teh ©');
	});

	it.each([
		'="teh (c)"',
		'{=TABLE(teh (c))}',
		'+IF(TRUE, "teh (c)", "")',
		"'teh (c)",
		'12/7/2026',
		'1/2',
		'TRUE',
		'12.5%',
		'#REF!',
	])('leaves %s to the cell input parser', (text) => {
		expect(isProofableCellInput(text)).toBe(false);
		expect(correctCellInput(text, '', proofing)).toBe(text);
	});
});
