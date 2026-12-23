import { describe, expect, it } from 'vitest';
import { intersectRegions, regionArea } from './polygon-region';
import { strokeOutline, type Polyline, type StrokeStyle } from './stroke-outline';

const style: StrokeStyle = {
	width: 2,
	cap: 0,
	join: 0,
	miterLimit: 10,
	dash: [],
	dashPhase: 0,
};
const area = (line: Polyline, change: Partial<StrokeStyle> = {}) =>
	regionArea(
		intersectRegions(
			{ polygons: strokeOutline([line], { ...style, ...change }, 0.001)! },
			undefined,
			{ left: 1e6 },
		)!,
	);
const straight: Polyline = {
	points: [
		[0, 0],
		[10, 0],
	],
	closed: false,
};
const corner: Polyline = {
	points: [
		[0, 0],
		[10, 0],
		[10, 10],
	],
	closed: false,
};

describe('strokeOutline', () => {
	it('draws caps', () => {
		expect(area(straight)).toBeCloseTo(20, 6);
		expect(area(straight, { cap: 1 })).toBeCloseTo(20 + Math.PI, 1);
		expect(area(straight, { cap: 2 })).toBeCloseTo(24, 6);
	});

	it('draws joins, and bevels a mitre past its limit', () => {
		// Two bands of 20 share a unit square inside the turn; the join fills the one outside.
		expect(area(corner)).toBeCloseTo(40, 6);
		expect(area(corner, { join: 2 })).toBeCloseTo(39.5, 6);
		expect(area(corner, { join: 1 })).toBeCloseTo(39 + Math.PI / 4, 1);
		expect(area(corner, { miterLimit: 1.2 })).toBeCloseTo(39.5, 6);
	});

	it('closes a closed line without caps', () => {
		const points: Polyline['points'] = [
			[0, 0],
			[10, 0],
			[10, 10],
			[0, 10],
		];
		expect(area({ points, closed: true }, { cap: 2 })).toBeCloseTo(12 * 12 - 8 * 8, 6);
	});

	it('cuts dashes from the phase on, and dots of no length only with caps', () => {
		expect(area(straight, { dash: [3, 1] })).toBeCloseTo((3 + 3 + 2) * 2, 6);
		expect(area(straight, { dash: [3, 1], dashPhase: 2 })).toBeCloseTo((1 + 3 + 3) * 2, 6);
		expect(area(straight, { dash: [2], dashPhase: 1 })).toBeCloseTo((1 + 2 + 2) * 2, 6);
		expect(strokeOutline([straight], { ...style, dash: [0, 4] }, 0.1)).toHaveLength(0);
		expect(strokeOutline([straight], { ...style, dash: [0, 4], cap: 1 }, 0.1)).toHaveLength(3);
	});

	it('refuses a line of too many dashes', () => {
		expect(strokeOutline([straight], { ...style, dash: [1e-5, 1e-5] }, 0.1)).toBeUndefined();
	});
});
