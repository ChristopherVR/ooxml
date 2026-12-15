import { describe, expect, it } from 'vitest';

import type { PptxElement } from 'ooxml-core/pptx';
import { shapeSelectionDimension } from './element-operations';

const a: PptxElement = { id: 'a', type: 'shape', x: 10, y: 20, width: 100, height: 50 };
const b: PptxElement = {
	id: 'b',
	type: 'text',
	x: 250,
	y: 100,
	width: 120,
	height: 90,
	text: 'Sample',
	locks: { noChangeAspect: true },
};
const ids = ['a', 'b'];

describe('Shape Format dimensions', () => {
	it('matches PowerPoint 16 ShapeRange sizing with only the second aspect locked', () => {
		const width = shapeSelectionDimension([a, b], ids, 'width', 9600)!;
		expect(width.value).toBeUndefined();
		const changes = width.patches(200);
		expect(changes.get('a')).toEqual({ width: 200 });
		expect(changes.get('b')).toEqual({ width: 200, height: 150 });
		const after = [a, b].map((shape) => ({ ...shape, ...changes.get(shape.id) }));
		expect(shapeSelectionDimension(after, ids, 'width', 9600)?.value).toBe(200);
		const height = shapeSelectionDimension(after, ids, 'height', 9600)!;
		expect(height.value).toBeUndefined();
		expect(height.patches(75).get('a')).toEqual({ height: 75 });
		expect(height.patches(75).get('b')).toEqual({ height: 75, width: 100 });
	});

	it('intersects locked ranges before preparing any patches', () => {
		const dimension = shapeSelectionDimension(
			[b, { ...a, width: 20, height: 80, locks: b.locks }],
			ids,
			'width',
			9600,
		)!;
		expect(dimension.min).toBeCloseTo(4 / 3);
		expect(dimension.max).toBe(2400);
		for (const value of [1, 2401, NaN, Infinity]) expect(dimension.patches(value).size).toBe(0);
		expect(dimension.patches(2400).get('a')).toEqual({ width: 2400, height: 9600 });
		expect(dimension.patches(120).has('b')).toBe(false);
	});

	it('rejects stale or ambiguous members and inaccessible geometry', () => {
		for (const elements of [
			[a],
			[a, b, b],
			[a, { ...b, height: 0 }],
			[a, { ...b, locks: { noResize: true } }],
			[a, { ...b, locks: { noSelect: true } }],
		]) {
			expect(shapeSelectionDimension(elements, ids, 'width', 9600)).toBeUndefined();
		}
		expect(shapeSelectionDimension([a, b], ['a', 'a'], 'width', 9600)).toBeUndefined();
	});
});
