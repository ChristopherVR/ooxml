import { describe, expect, it } from 'vitest';

import { bevelMarkup, resetBevelIds } from './chart-format-3d-svg';

// A material or lighting rig name read from the file is looked up in a table;
// a name that is only a member of Object.prototype must read as an unknown name.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const rects = [{ x: 0, y: 0, w: 120, h: 80 }];
const bevelTop = { type: 'angle', width: 6, height: 6 };

function markup(threeD: { material?: string; lighting?: string }): string {
	resetBevelIds();
	return bevelMarkup(rects, { bevelTop, ...threeD });
}

describe('chart 3-D format names', () => {
	for (const name of NAMES) {
		it(`material ${name} draws like an unknown material`, () => {
			expect(markup({ material: name })).toBe(markup({ material: 'notAName' }));
		});

		it(`lighting rig ${name} draws like an unknown rig`, () => {
			const drawn = markup({ lighting: name });
			expect(drawn).toBe(markup({ lighting: 'notAName' }));
			expect(drawn).not.toContain('NaN');
		});
	}
});
