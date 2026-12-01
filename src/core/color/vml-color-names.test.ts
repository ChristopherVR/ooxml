import { describe, expect, it } from 'vitest';
import { parseVmlColor } from './vml-color';

// A VML colour name is file text; one that is only a member of Object.prototype is no colour.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

describe('VML colour names', () => {
	it('still reads a named colour', () => {
		expect(parseVmlColor('red')).toBe(parseVmlColor('#ff0000'));
	});

	it.each(PROTOTYPE_NAMES)('reads %s like an unknown name', (name) => {
		expect(parseVmlColor(name)).toBe(parseVmlColor('notacolour'));
	});
});
