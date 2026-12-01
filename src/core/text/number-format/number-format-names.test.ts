import { describe, expect, it } from 'vitest';
import { tokenizeSection } from './tokenizer';

// The bracket text of a number format code is looked up among the real
// colour names; a name that is only a member of Object.prototype is an unknown bracket.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

describe('number format colour names', () => {
	it('still reads a real colour', () => {
		expect(tokenizeSection('0.00[Red]').color).toBe('#FF0000');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads [${name}] like an unknown bracket`, () => {
			const section = tokenizeSection(`0.00[${name}]`);
			expect(section.color).toBeUndefined();
			expect(section).toEqual(tokenizeSection('0.00[notAColour]'));
		});
	}
});
