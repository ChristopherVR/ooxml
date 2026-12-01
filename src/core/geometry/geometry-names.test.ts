import { describe, expect, it } from 'vitest';
import { pictureTileAlignment, pictureTileGeometry } from './picture-tile';
import {
	getPresetConnectionSites,
	lookupPresetConnectionSites,
} from './preset-connection-sites-table';
import { normalizeStShapeType } from './preset-geometry-names';
import { getPresetShapeClipPath } from './preset-shape-clip-paths';
import { evaluatePresetShape, lookupPresetShape } from './preset-shape-evaluator';
import { getPresetTextRect, lookupPresetTextRectOverride } from './preset-text-rect-table';

// A tile alignment or a preset shape name read from the file is looked up in
// tables of real names; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const UNKNOWN = 'notAShape';

describe('picture tile alignment', () => {
	it('still reads a real alignment', () => {
		expect(pictureTileAlignment('br')).toEqual({ x: 1, y: 1 });
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads alignment ${name} like an unknown alignment`, () => {
			expect(pictureTileAlignment(name)).toEqual(pictureTileAlignment(UNKNOWN));
			expect(
				pictureTileGeometry(
					{ width: 100, height: 100 },
					{ width: 10, height: 10 },
					{ alignment: name },
				),
			).toEqual(
				pictureTileGeometry(
					{ width: 100, height: 100 },
					{ width: 10, height: 10 },
					{ alignment: UNKNOWN },
				),
			);
		});
	}
});

describe('preset shape names', () => {
	it('still finds real presets', () => {
		expect(lookupPresetShape('roundRect')).toBeDefined();
		expect(normalizeStShapeType('oval')).toBe('ellipse');
		expect(getPresetConnectionSites('rect', 100, 100)?.length).toBeGreaterThan(0);
	});

	const CHECKS: Record<string, (name: string) => unknown> = {
		normalizeStShapeType: (name) => normalizeStShapeType(name),
		lookupPresetShape: (name) => lookupPresetShape(name),
		evaluatePresetShape: (name) => evaluatePresetShape(name, 100, 50),
		lookupPresetConnectionSites: (name) => lookupPresetConnectionSites(name),
		getPresetConnectionSites: (name) => getPresetConnectionSites(name, 100, 50),
		lookupPresetTextRectOverride: (name) => lookupPresetTextRectOverride(name),
		getPresetTextRect: (name) => getPresetTextRect(name, 100, 50),
		getPresetShapeClipPath: (name) => getPresetShapeClipPath(name),
	};
	for (const [label, read] of Object.entries(CHECKS)) {
		for (const name of PROTOTYPE_NAMES) {
			it(`${label} reads ${name} like an unknown name`, () => {
				expect(read(name)).toEqual(read(UNKNOWN));
			});
		}
	}
});
