import { describe, expect, it } from 'vitest';
import { WARP_PATH_GENERATORS } from '../text-warp-path';
import {
	warpAdjustmentValues,
	warpHandlePoint,
	warpPresetAdjustments,
	warpValueAt,
	withWarpAdjustment,
} from './adjustment-handles';

describe('WordArt adjustment handles', () => {
	it('gives every transform at least one adjustment, within its limits', () => {
		for (const preset of Object.keys(WARP_PATH_GENERATORS)) {
			const items = warpPresetAdjustments(preset);
			expect(items.length, preset).toBeGreaterThan(0);
			for (const item of items) {
				expect(item.default, preset).toBeGreaterThanOrEqual(item.min);
				expect(item.default, preset).toBeLessThanOrEqual(item.max);
			}
		}
		expect(warpPresetAdjustments('textNoShape')).toEqual([]);
		expect(warpPresetAdjustments('constructor')).toEqual([]);
	});

	it('names two adjustments adj1 and adj2', () => {
		expect(warpPresetAdjustments('textWave1').map((item) => item.name)).toEqual(['adj1', 'adj2']);
		expect(warpPresetAdjustments('textInflate').map((item) => item.name)).toEqual(['adj']);
	});

	it('finds the value its own handle shows', () => {
		for (const preset of Object.keys(WARP_PATH_GENERATORS)) {
			const warp = { preset, guides: [] };
			warpPresetAdjustments(preset).forEach((item, index) => {
				const point = warpHandlePoint(warp, index, 300, 120)!;
				expect(Math.abs(warpValueAt(item, point, 300, 120) - item.default), preset).toBeLessThan(2);
			});
		}
	});

	it('changes one guide, keeps the others and stays in range', () => {
		const [height, shift] = warpPresetAdjustments('textWave1');
		const warp = { preset: 'textWave1', guides: [{ name: 'adj1', formula: 'val 5000' }] };
		const moved = withWarpAdjustment(warp, shift!, 99999);
		expect(moved.guides).toEqual([
			{ name: 'adj1', formula: 'val 5000' },
			{ name: 'adj2', formula: 'val 10000' },
		]);
		expect(warpAdjustmentValues(moved)).toEqual([5000, 10000]);
		expect(withWarpAdjustment(moved, height!, 1).guides?.[0]).toEqual({
			name: 'adj1',
			formula: 'val 1',
		});
		expect(warp.guides).toHaveLength(1);
	});

	it('survives an empty box', () => {
		const [item] = warpPresetAdjustments('textInflate');
		expect(warpValueAt(item!, { x: 1, y: 1 }, 0, 0)).toBe(item!.default);
	});
});
