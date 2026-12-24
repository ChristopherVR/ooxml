import { describe, expect, it } from 'vitest';
import { shapeStroke } from './shape-paint';

// A drawing line dash name read from the file is looked up in a table of
// real presets; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const strokeOf = (dash: string) => shapeStroke({ line: { widthEmu: 12700, dash } } as never, 1);

describe('xlsx shape stroke dash names', () => {
	it('still dashes a real preset', () => {
		expect(strokeOf('dash').dash).toBeTypeOf('string');
	});

	it('draws the dashes and spaces the shape gives itself', () => {
		const customDash = [{ dash: 500_000, space: 200_000 }];
		const custom = shapeStroke({ line: { widthEmu: 19_050, customDash } } as never, 1);
		expect(custom.dash).toBe('10 4');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads ${name} like an unknown dash name`, () => {
			expect(strokeOf(name)).toEqual(strokeOf('notADash'));
			expect(strokeOf(name).dash).toBeUndefined();
		});
	}
});
