import { describe, expect, it } from 'vitest';
import {
	boxesCrossed,
	lineOfDrag,
	nearestSide,
	sidesAlong,
	unionOf,
	type Box,
} from './table-freeform-geometry';

/** Two rows of three cells, each 100 by 40. */
const cells: Box[] = [0, 1].flatMap((row) =>
	[0, 1, 2].map((column) => ({
		left: column * 100,
		top: row * 40,
		right: column * 100 + 100,
		bottom: row * 40 + 40,
	})),
);

describe('Draw Table line geometry', () => {
	it('straightens a drag along its longer direction', () => {
		expect(lineOfDrag({ x: 10, y: 20 }, { x: 200, y: 24 })).toEqual({
			direction: 'horizontal',
			at: 22,
			from: 10,
			to: 200,
		});
		expect(lineOfDrag({ x: 50, y: 70 }, { x: 54, y: 5 })).toEqual({
			direction: 'vertical',
			at: 52,
			from: 5,
			to: 70,
		});
	});

	it('crosses the cells it covers at least half of', () => {
		expect(boxesCrossed(cells, { direction: 'vertical', at: 50, from: 2, to: 78 })).toEqual([0, 3]);
		expect(boxesCrossed(cells, { direction: 'vertical', at: 50, from: 2, to: 50 })).toEqual([0]);
		expect(boxesCrossed(cells, { direction: 'horizontal', at: 20, from: 10, to: 160 })).toEqual([
			0, 1,
		]);
		// A line on the border between two cells runs through neither.
		expect(boxesCrossed(cells, { direction: 'vertical', at: 100, from: 0, to: 80 })).toEqual([]);
	});

	it('finds both sides of the line an eraser is dragged along', () => {
		expect(sidesAlong(cells, { direction: 'vertical', at: 102, from: 2, to: 78 }, 5)).toEqual([
			{ index: 0, side: 'right' },
			{ index: 1, side: 'left' },
			{ index: 3, side: 'right' },
			{ index: 4, side: 'left' },
		]);
		expect(sidesAlong(cells, { direction: 'horizontal', at: 20, from: 0, to: 300 }, 5)).toEqual([]);
	});

	it('names the nearest side and joins the pieces of a merged cell', () => {
		expect(nearestSide(cells[0]!, 97, 20)).toEqual({ side: 'right', distance: 3 });
		expect(unionOf([cells[0]!, cells[3]!])).toEqual({ left: 0, top: 0, right: 100, bottom: 80 });
	});
});
