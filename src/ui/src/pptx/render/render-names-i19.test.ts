import { describe, expect, it } from 'vitest';
import { resolveFilterPresetSubtype } from './animation-filter-effects';
import { getMaterialCssOverrides } from './visual-3d-materials';

// A material preset name (a:sp3d/@prstMaterial) and an animation filter
// subtype token (p:animEffect/@filter="wipe(token)") are read from the file and looked up in a
// table of real names; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

describe('material preset names', () => {
	it('still reads a real material', () => {
		expect(getMaterialCssOverrides('metal')).toHaveProperty('filter');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads the material ${name} like an unknown material`, () => {
			const unknown = getMaterialCssOverrides('notAName' as never);
			expect(unknown).toEqual({});
			expect(getMaterialCssOverrides(name as never)).toStrictEqual(unknown);
		});
	}
});

describe('animation filter subtype tokens', () => {
	const anim = (family: string, subtype: string) =>
		({ effectFilter: { family, subtype } }) as Parameters<typeof resolveFilterPresetSubtype>[0];

	it('still reads a real wipe and barn token', () => {
		expect(resolveFilterPresetSubtype(anim('wipe', 'left'))).toBe(8);
		expect(resolveFilterPresetSubtype(anim('barn', 'inVertical'))).toBe(21);
	});

	for (const name of PROTOTYPE_NAMES) {
		for (const family of ['wipe', 'barn']) {
			it(`reads ${family}(${name}) like an unknown token`, () => {
				expect(resolveFilterPresetSubtype(anim(family, 'notAName'))).toBeUndefined();
				expect(resolveFilterPresetSubtype(anim(family, name))).toBeUndefined();
			});
		}
	}
});
