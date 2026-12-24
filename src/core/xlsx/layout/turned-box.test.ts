// The anchor of a shape turned near a quarter has the sides swapped about the centre, as Excel
// saves it: every edit, save and reader agrees on that.
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import type { UnsupportedDrawingObject, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { anchorToPixelBox, pixelBoxToAnchor, type PixelBox } from './anchors';
import { createGridMetrics } from './metrics';
import { repairTurnedAnchors, swapsAnchorSides, turnedBox } from './turned-box';

type Shape = UnsupportedDrawingObject & { shape: ShapeNode };
const only = (book: Workbook) => book.sheets[0]!.drawings[0] as Shape;
const rounded = ({ x, y, w, h }: PixelBox) => ({
	x: Math.round(x),
	y: Math.round(y),
	w: Math.round(w),
	h: Math.round(h),
});
const anchorBox = (book: Workbook, drawing = only(book)) =>
	rounded(anchorToPixelBox(book.sheets[0]!, drawing.anchor));
const ownBox = (book: Workbook, drawing = only(book)) =>
	rounded(turnedBox(anchorBox(book, drawing), drawing.shape.rotation));

function drawn(box: PixelBox, like: 'oneCell' | 'twoCell' = 'twoCell', preset = 'rect') {
	const book = createWorkbook();
	const sheet = book.sheets[0]!;
	const edit = createEditSession(book, { recalc: false });
	const anchor = pixelBoxToAnchor(sheet, box, createGridMetrics(sheet), like);
	edit.addShape(0, anchor, { kind: 'preset', preset, name: 'S' });
	return { book, edit };
}
const reopen = async (book: Workbook) => loadXlsx(await saveXlsx(book));

const own = { x: 200, y: 200, w: 120, h: 40 };
const swapped = { x: 240, y: 160, w: 40, h: 120 };

describe('anchors of turned shapes', () => {
	it('swaps the sides from 45 to 135 and 225 to 315 degrees', () => {
		const turns = [0, 44, 45, 90, 134, 135, 180, 224, 225, 270, 314, 315, -90, 450];
		expect(turns.filter(swapsAnchorSides)).toEqual([45, 90, 134, 225, 270, 314, -90, 450]);
	});

	it.each(['oneCell', 'twoCell'] as const)(
		'swaps a %s anchor when a turn crosses a boundary, in one undo step',
		(like) => {
			const { book, edit } = drawn(own, like);
			edit.rotateDrawing(0, 0, 30);
			expect(anchorBox(book)).toEqual(own);
			edit.rotateDrawing(0, 0, 60);
			expect(anchorBox(book)).toEqual(swapped);
			expect(ownBox(book)).toEqual(own);
			edit.rotateDrawing(0, 0, 90);
			expect(anchorBox(book)).toEqual(own);
			edit.undo();
			expect(anchorBox(book)).toEqual(swapped);
			expect(only(book).shape.rotation).toBe(90);
			// 45 degrees swaps the sides and its mirror image, 315, does not.
			edit.rotateDrawing(0, 0, -45);
			edit.flipDrawing(0, 0, 'horizontal');
			expect(only(book).shape.rotation).toBe(315);
			expect(anchorBox(book)).toEqual(own);
		},
	);

	it('keeps the anchor on the sheet and a line without height without one', () => {
		const { book, edit } = drawn({ x: 0, y: 0, w: 200, h: 20 });
		edit.rotateDrawing(0, 0, 90);
		expect(anchorBox(book)).toEqual({ x: 90, y: 0, w: 20, h: 200 });
		const line = drawn({ x: 100, y: 100, w: 80, h: 0 }, 'twoCell', 'line');
		line.edit.rotateDrawing(0, 0, 90);
		const { from, to } = only(line.book).anchor;
		expect([from.col, from.colOffset]).toEqual([to!.col, to!.colOffset]);
	});

	it('saves the swapped anchor and reads it back, also for a file it is not swapped in', async () => {
		const { book, edit } = drawn(own);
		const before = structuredClone(only(book).anchor);
		edit.rotateDrawing(0, 0, 90);
		const back = await reopen(book);
		expect(anchorBox(back)).toEqual(swapped);
		expect(only(back).shape.frame).toMatchObject({ width: 120 * 9525, height: 40 * 9525 });
		// As earlier releases saved it.
		only(book).anchor = before;
		const repaired = await reopen(book);
		expect(anchorBox(repaired)).toEqual(swapped);
		expect(ownBox(await reopen(repaired))).toEqual(own);
	});

	it('leaves an anchor alone when the size of the shape does not clearly tell', () => {
		const { book, edit } = drawn(own);
		edit.rotateDrawing(0, 0, 90);
		const { anchor, shape } = only(book);
		// The columns under the shape are now wider.
		book.sheets[0]!.columns.push({ min: 0, max: 9, width: 30, customWidth: true });
		repairTurnedAnchors(book.sheets[0]!);
		expect(only(book).anchor).toBe(anchor);
		shape.frame = { x: 0, y: 0, width: 0, height: 0 };
		repairTurnedAnchors(book.sheets[0]!);
		expect(only(book).anchor).toBe(anchor);
	});

	it('measures a resize and the size fields along the shape', () => {
		const { book, edit } = drawn(own);
		edit.rotateDrawing(0, 0, 90);
		const sheet = book.sheets[0]!;
		edit.setDrawingAnchor(
			0,
			0,
			pixelBoxToAnchor(sheet, { ...swapped, h: 180 }, createGridMetrics(sheet), 'twoCell'),
		);
		expect(only(book).shape.frame).toMatchObject({ width: 180 * 9525, height: 40 * 9525 });
		edit.formatDrawing(0, 0, { kind: 'size', width: 90, height: 30 });
		expect(anchorBox(book)).toMatchObject({ w: 30, h: 90 });
		expect(only(book).shape.frame).toMatchObject({ width: 90 * 9525, height: 30 * 9525 });
	});

	it('groups, saves, turns and ungroups turned shapes in place', async () => {
		const { book, edit } = drawn(own);
		const sheet = book.sheets[0]!;
		edit.addShape(
			0,
			pixelBoxToAnchor(sheet, { x: 300, y: 170, w: 60, h: 30 }, createGridMetrics(sheet)),
			{ kind: 'preset', preset: 'ellipse', name: 'O' },
		);
		edit.rotateDrawing(0, 0, 90);
		edit.groupDrawings(0, [0, 1], 'G');
		expect(anchorBox(book)).toEqual({ x: 240, y: 160, w: 120, h: 120 });
		expect(only(book).shape.children![0]!.frame).toMatchObject({
			width: 120 * 9525,
			height: 40 * 9525,
		});
		edit.rotateDrawing(0, 0, 90);
		const back = await reopen(book);
		createEditSession(back, { recalc: false }).ungroupDrawing(0, 0);
		const [first, second] = back.sheets[0]!.drawings as Shape[];
		// The first is upside down now, the second a quarter turned about the centre of the group.
		expect(first!.shape.rotation).toBe(180);
		expect(anchorBox(back, first)).toEqual({ x: 240, y: 160, w: 120, h: 40 });
		expect(second!.shape.rotation).toBe(90);
		expect(ownBox(back, second)).toMatchObject({ w: 60, h: 30 });
		expect(anchorBox(back, second)).toMatchObject({ w: 30, h: 60 });
	});
});
