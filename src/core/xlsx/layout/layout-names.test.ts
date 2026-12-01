import { describe, expect, it } from 'vitest';
import { shapeColor } from './shape-paint';

// A scheme colour name read from a drawing shape is looked up among the real
// theme slots; a name that is only a member of Object.prototype is an unknown slot. (The dash
// presets of the same file are covered by shape-dash-names.test.ts.)
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const theme = { colors: Array.from({ length: 12 }, () => '336699') } as never;
const scheme = (value: string) => ({ kind: 'scheme' as const, value, transforms: [] });

describe('shape scheme colour names', () => {
	it('still resolves a real slot', () => {
		expect(shapeColor(scheme('accent1'), theme)).toBe('#336699');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads the scheme colour ${name} like an unknown slot`, () => {
			expect(shapeColor(scheme(name), theme)).toEqual(shapeColor(scheme('notASlot'), theme));
			expect(shapeColor(scheme(name), theme)).toBeUndefined();
		});
	}
});
