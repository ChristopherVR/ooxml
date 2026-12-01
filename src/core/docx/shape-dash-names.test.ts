import { describe, expect, it } from 'vitest';
import { shapeAppearance } from './shape-svg';

// A drawing line dash name read from the file is looked up in a table of
// real presets; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const appearanceOf = (dash: string) =>
	shapeAppearance({ preset: 'rect', line: { widthEmu: 12700, dash } } as never);

describe('docx shape dash names', () => {
	it('still dashes a real preset', () => {
		expect(appearanceOf('dash').dash).toBeTypeOf('string');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads ${name} like an unknown dash name`, () => {
			expect(appearanceOf(name)).toEqual(appearanceOf('notADash'));
			expect(appearanceOf(name).dash).toBeUndefined();
		});
	}
});
