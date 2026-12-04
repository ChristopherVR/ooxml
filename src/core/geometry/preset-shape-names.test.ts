import { describe, expect, it } from 'vitest';
import { PRESET_SHAPE_GEOMETRY_TABLE } from './preset-shape-definitions-table';
import { lookupPresetShape } from './preset-shape-evaluator';
import { isPresetShapeName, presetShapeNames } from './preset-shape-names';

describe('preset shape names', () => {
	it('are the keys of the evaluator table', () => {
		expect([...presetShapeNames()].sort()).toEqual(Object.keys(PRESET_SHAPE_GEOMETRY_TABLE).sort());
	});

	it.each(['rect', 'RoundRect', 'ROUNDRECT', 'cylinder', 'gear9', '', 'notAShape', 'constructor'])(
		'accept %j exactly when the evaluator finds it',
		(name) => {
			expect(isPresetShapeName(name)).toBe(lookupPresetShape(name) !== undefined);
		},
	);
});
