import { describe, expect, it } from 'vitest';
import {
	anchorToPixelBox,
	createGridMetrics,
	createWorksheet,
	layoutRemoteSelections,
	mirroredBorders,
	mirroredText,
	onPlane,
	pixelBoxToAnchor,
	planeBox,
	planeX,
	rangePlaneBox,
	screenKey,
	type DrawingAnchor,
} from '../index';

const sheet = createWorksheet('S', 1);
const ltr = createGridMetrics(sheet, { zoom: 100 });
const rtl = createGridMetrics(sheet, { zoom: 100, rightToLeft: true });

describe('the right-to-left mapping', () => {
	it('is off unless asked for, and leaves the measures of the columns alone', () => {
		expect('rightToLeft' in ltr).toBe(false);
		expect(rtl.colLeft(3)).toBe(ltr.colLeft(3));
		expect(rtl.colAt(200)).toBe(ltr.colAt(200));
		expect(planeX(ltr, 30, 10)).toBe(30);
		const box = { x: 1, y: 2, w: 3, h: 4 };
		expect(planeBox(ltr, box)).toBe(box);
	});

	it('puts a later column to the left of an earlier one', () => {
		const at = (col: number) =>
			rangePlaneBox(rtl, { start: { row: 0, col }, end: { row: 0, col } });
		expect(at(0)).toEqual({ x: -64, y: 0, w: 64, h: 20 });
		expect(at(1).x + at(1).w).toBe(at(0).x);
		expect(Object.is(planeX(rtl, 0), 0)).toBe(true);
	});

	it('is its own inverse', () => {
		const box = { x: 70, y: 5, w: 33, h: 9 };
		expect(planeBox(rtl, planeBox(rtl, box))).toEqual(box);
	});

	it('keeps a box from crossing the edge of column A', () => {
		expect(onPlane(ltr, -5, 40)).toBe(0);
		expect(onPlane(ltr, 5, 40)).toBe(5);
		expect(onPlane(rtl, -20, 40)).toBe(-40);
		expect(onPlane(rtl, -90, 40)).toBe(-90);
	});

	it('mirrors where an anchor shows without changing the anchor', () => {
		const anchor: DrawingAnchor = {
			from: { row: 1, col: 2, colOffset: 95250, rowOffset: 0 },
			to: { row: 4, col: 5, colOffset: 0, rowOffset: 0 },
		} as DrawingAnchor;
		const plain = anchorToPixelBox(sheet, anchor, ltr);
		const turned = anchorToPixelBox(sheet, anchor, rtl);
		expect(turned).toEqual({ ...plain, x: -plain.x - plain.w });
		expect(pixelBoxToAnchor(sheet, turned, rtl, anchor)).toEqual(
			pixelBoxToAnchor(sheet, plain, ltr, anchor),
		);
	});

	it('swaps borders and the overflow side, not the text itself', () => {
		const left = { style: 'thin', widthPx: 1, color: '#000' } as never;
		expect(mirroredBorders({ left })).toEqual({ right: left });
		const none = {};
		expect(mirroredBorders(none)).toBe(none);
		expect(mirroredText({ hAlign: 'left' as const }).hAlign).toBe('right');
		expect(mirroredText({ hAlign: 'center' as const }).hAlign).toBe('center');
	});

	it('moves the way an arrow points, and Home still goes to column A', () => {
		expect(screenKey(rtl, 'left')).toBe('right');
		expect(screenKey(rtl, 'ctrlRight')).toBe('ctrlLeft');
		expect(screenKey(rtl, 'up')).toBe('up');
		expect(screenKey(rtl, 'home')).toBe('home');
		expect(screenKey(ltr, 'left')).toBe('left');
	});

	it('places collaborators over the cells as shown', () => {
		const at = { row: 0, col: 1 };
		const [box] = layoutRemoteSelections(
			rtl,
			[{ clientId: 1, userName: 'A', userColor: '#f00', sheet: 0, range: { start: at, end: at } }],
			{ sheet: 0, maxRow: 9, maxCol: 9 },
		);
		expect(box).toMatchObject({ x: -128, w: 64 });
	});
});
