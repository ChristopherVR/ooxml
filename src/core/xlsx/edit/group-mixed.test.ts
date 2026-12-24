import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { anchorToPixelBox, pixelBoxToAnchor } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import { turnedBox } from '../layout/turned-box';
import type { DrawingObject, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import {
	canGroupDrawings,
	canRegroupDrawings,
	canUngroupDrawing,
	nextGroupName,
} from './group-drawings';
import { canReorderGroupChild } from './group-order';
import { canRotateDrawing } from './arrange-drawings';
import { createEditSession } from './session';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const PT = 96 / 72;
type Edit = ReturnType<typeof createEditSession>;
const reopen = async (workbook: Workbook) => loadXlsx(await saveXlsx(workbook));
const shapeOf = (drawing: DrawingObject | undefined) =>
	drawing?.kind === 'unsupported' ? drawing.shape : undefined;
/** Left, Top, Width and Height as Excel reports them: a shape's box before it is turned. */
const boxOf = (workbook: Workbook, drawing: DrawingObject | undefined) => {
	const sheet = workbook.sheets[0]!;
	const box = turnedBox(
		anchorToPixelBox(sheet, drawing!.anchor, createGridMetrics(sheet, { zoom: 100 })),
		shapeOf(drawing)?.rotation,
	);
	return {
		x: Math.round((box.x / PT) * 10) / 10,
		y: Math.round((box.y / PT) * 10) / 10,
		w: Math.round((box.w / PT) * 10) / 10,
		h: Math.round((box.h / PT) * 10) / 10,
	};
};
const at = (workbook: Workbook, x: number, y: number, w: number, h: number) =>
	pixelBoxToAnchor(
		workbook.sheets[0]!,
		{ x: x * PT, y: y * PT, w: w * PT, h: h * PT },
		createGridMetrics(workbook.sheets[0]!, { zoom: 100 }),
	);

function mixedSheet(): { book: Workbook; edit: Edit } {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.setRangeValues(0, { row: 0, col: 0 }, [
		['a', 1],
		['b', 2],
	]);
	edit.addShape(0, at(book, 100, 50, 80, 40), { kind: 'preset', preset: 'rect', name: 'Rect' });
	edit.addImage(0, PNG, 'image/png', at(book, 40, 150, 60, 30), 'Pic');
	edit.addChart(0, {
		anchor: at(book, 320, 120, 200, 120),
		chartType: 'column',
		title: 'Sales',
		showLegend: true,
		series: [
			{
				valuesRef: 'Sheet1!$B$1:$B$2',
				categoriesRef: 'Sheet1!$A$1:$A$2',
				categories: [],
				values: [],
			},
		],
	});
	return { book, edit };
}

it('groups a shape, a picture and a chart into one group Excel can read', async () => {
	const { book, edit } = mixedSheet();
	const sheet = book.sheets[0]!;
	expect(canGroupDrawings(sheet, [0, 1, 2])).toBe(true);
	expect(edit.groupDrawings(0, [0, 1, 2], 'Group 1')).toBe(0);
	expect(sheet.drawings).toHaveLength(1);
	expect(boxOf(book, sheet.drawings[0])).toEqual({ x: 40, y: 50, w: 480, h: 190 });
	expect(canRotateDrawing(sheet.drawings[0])).toBe(false);

	const bytes = await saveXlsx(book);
	const zip = await JSZip.loadAsync(bytes);
	const xml = (await zip.file('xl/drawings/drawing1.xml')?.async('text')) ?? '';
	// Excel's own group: its frame is the children's box on the sheet, child space the same.
	const frame =
		/<xdr:grpSpPr><a:xfrm><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/><a:chOff x="(\d+)" y="(\d+)"\/><a:chExt cx="(\d+)" cy="(\d+)"\/>/.exec(
			xml,
		);
	expect(frame).not.toBeNull();
	expect(frame!.slice(1, 5)).toEqual(frame!.slice(5, 9));
	expect(Number(frame![3]) / 12700).toBeCloseTo(480, 0);
	expect(xml).toMatch(/<xdr:pic[ >]/);
	expect(xml).toContain('<xdr:graphicFrame');
	expect(xml.match(/<xdr:grpSp>/g)).toHaveLength(1);
	const ids = [...xml.matchAll(/cNvPr id="(\d+)"/g)].map((m) => m[1]);
	expect(new Set(ids).size).toBe(ids.length);

	const loaded = await loadXlsx(bytes);
	const group = shapeOf(loaded.sheets[0]?.drawings[0]);
	expect(group?.kind).toBe('group');
	expect(group?.children?.map((child) => child.kind)).toEqual(['shape', 'picture', 'graphicFrame']);
	expect(group?.children?.[1]?.member).toMatchObject({ kind: 'image' });
	expect(group?.children?.[2]?.member).toMatchObject({ kind: 'chart', chartType: 'column' });
	expect(canUngroupDrawing(loaded.sheets[0]?.drawings[0])).toBe(true);

	// Save again: the reread group saves the same members.
	const again = await reopen(loaded);
	expect(shapeOf(again.sheets[0]?.drawings[0])?.children?.map((child) => child.kind)).toEqual([
		'shape',
		'picture',
		'graphicFrame',
	]);
});

it('ungroups pictures and charts back onto the sheet at their old positions, with undo', async () => {
	const { book, edit } = mixedSheet();
	const before = book.sheets[0]!.drawings.map((d) => boxOf(book, d));
	edit.groupDrawings(0, [0, 1, 2], 'Group 1');
	const loaded = await reopen(book);
	const session = createEditSession(loaded, { recalc: false });
	expect(session.ungroupDrawing(0, 0)).toEqual([0, 1, 2]);
	const sheet = loaded.sheets[0]!;
	expect(sheet.drawings.map((d) => d.kind)).toEqual(['unsupported', 'image', 'chart']);
	expect(sheet.drawings.map((d) => boxOf(loaded, d))).toEqual(before);
	expect(canRegroupDrawings(loaded, 0, [0, 1, 2])).toBe(true);
	expect(canRegroupDrawings(loaded, 0, [0, 1])).toBe(false);
	const saved = await reopen(loaded);
	expect(saved.sheets[0]?.drawings.map((d) => d.kind)).toEqual(['unsupported', 'image', 'chart']);
	expect(session.regroupDrawings(0, [0, 1, 2])).toBe(0);
	expect(shapeOf(sheet.drawings[0])?.name).toBe('Group 1');
	expect(canRegroupDrawings(loaded, 0, [0])).toBe(false);
	expect(session.undo()).toBe(true);
	expect(sheet.drawings.map((d) => d.kind)).toEqual(['unsupported', 'image', 'chart']);
	expect(session.undo()).toBe(true);
	expect(sheet.drawings).toHaveLength(1);
	expect(shapeOf(sheet.drawings[0])?.children).toHaveLength(3);
});

it('nests a group in a group and ungroups one level at a time', async () => {
	const { book, edit } = mixedSheet();
	edit.addShape(0, at(book, 220, 60, 90, 30), { kind: 'textBox', name: 'Text', text: 'Hi' });
	const sheet = book.sheets[0]!;
	expect(edit.groupDrawings(0, [0, 1], 'Inner')).toBe(0);
	expect(edit.groupDrawings(0, [0, 1, 2], 'Outer')).toBe(0);
	const outer = shapeOf(sheet.drawings[0]);
	expect(outer?.children?.map((child) => child.kind)).toEqual(['group', 'graphicFrame', 'shape']);
	expect(outer?.children?.[0]?.children?.map((child) => child.kind)).toEqual(['shape', 'picture']);
	const loaded = await reopen(book);
	const nested = shapeOf(loaded.sheets[0]?.drawings[0]);
	expect(nested?.children?.[0]).toMatchObject({ kind: 'group', name: 'Inner' });
	expect(nested?.children?.[0]?.children?.map((child) => child.kind)).toEqual(['shape', 'picture']);
	const session = createEditSession(loaded, { recalc: false });
	expect(session.ungroupDrawing(0, 0)).toEqual([0, 1, 2]);
	expect(loaded.sheets[0]?.drawings.map((d) => shapeOf(d)?.kind ?? d.kind)).toEqual([
		'group',
		'chart',
		'shape',
	]);
	expect(session.ungroupDrawing(0, 0)).toEqual([0, 1]);
	expect(loaded.sheets[0]?.drawings.map((d) => d.kind)).toEqual([
		'unsupported',
		'image',
		'chart',
		'unsupported',
	]);
});

it('places the children of a rotated and flipped group as Excel does', () => {
	// Measured with Excel: a 270 x 130 pt group rotated 30 degrees and flipped horizontally.
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.addShape(0, at(book, 100, 50, 80, 40), { kind: 'preset', preset: 'rect', name: 'Rect' });
	edit.addShape(0, at(book, 200, 120, 60, 60), { kind: 'preset', preset: 'ellipse', name: 'Oval' });
	edit.addImage(0, PNG, 'image/png', at(book, 40, 150, 60, 30), 'Pic');
	edit.addShape(0, at(book, 220, 60, 90, 30), { kind: 'textBox', name: 'Text', text: '' });
	edit.rotateDrawing(0, 0, 20);
	edit.rotateDrawing(0, 3, 15);
	edit.groupDrawings(0, [0, 1, 2, 3], 'G');
	edit.rotateDrawing(0, 0, 30);
	edit.flipDrawing(0, 0, 'horizontal');
	const group = shapeOf(book.sheets[0]?.drawings[0]);
	// Excel reads the flipped, turned group back as 330 degrees with the flip set.
	expect(group).toMatchObject({ rotation: 330, flipH: true });
	edit.ungroupDrawing(0, 0);
	const [rect, oval, pic, text] = book.sheets[0]!.drawings;
	expect(boxOf(book, rect)).toEqual({ x: 142.8, y: 38.5, w: 80, h: 40 });
	expect(shapeOf(rect)).toMatchObject({ rotation: 310, flipH: true });
	expect(boxOf(book, oval)).toMatchObject({ x: 114.9, y: 142.8 });
	expect(shapeOf(oval)).toMatchObject({ rotation: 330, flipH: true });
	expect(boxOf(book, pic)).toMatchObject({ x: 260.9, y: 90.8 });
	expect(pic).toMatchObject({ kind: 'image', rotation: 330, flipH: true });
	expect(boxOf(book, text)).toMatchObject({ x: 32.1, y: 110.4 });
	expect(shapeOf(text)?.rotation).toBe(315);
});

it('measures a turned shape by its quarter-turn box like Excel when grouping', () => {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.addShape(0, at(book, 100, 100, 80, 40), { kind: 'preset', preset: 'rect', name: 'A' });
	edit.addShape(0, at(book, 139, 119, 2, 2), { kind: 'preset', preset: 'rect', name: 'D' });
	edit.rotateDrawing(0, 0, 90);
	edit.groupDrawings(0, [0, 1], 'G');
	expect(boxOf(book, book.sheets[0]?.drawings[0])).toEqual({ x: 120, y: 80, w: 40, h: 80 });
});

it('hides and flips drawings like Excel, and refuses to rotate a chart', async () => {
	const { book, edit } = mixedSheet();
	const sheet = book.sheets[0]!;
	expect(canRotateDrawing(sheet.drawings[2])).toBe(false);
	edit.rotateDrawing(0, 2, 90);
	edit.flipDrawing(0, 2, 'horizontal');
	expect(sheet.drawings[2]).not.toHaveProperty('rotation');
	edit.setDrawingHidden(0, 2, true);
	expect(sheet.drawings[2]).toMatchObject({ hidden: true });
	const reopened = await reopen(book);
	expect(reopened.sheets[0]?.drawings[2]).toMatchObject({ kind: 'chart', hidden: true });
	expect(edit.undo()).toBe(true);
	expect(sheet.drawings[2]).not.toHaveProperty('hidden');
	// A flip turns a rotated picture the other way round, as Excel's Flip Horizontal does.
	edit.rotateDrawing(0, 1, 30);
	edit.flipDrawing(0, 1, 'horizontal');
	expect(sheet.drawings[1]).toMatchObject({ rotation: 330, flipH: true });
});

it('reorders the children of a group and keeps the order through a save', async () => {
	const { book, edit } = mixedSheet();
	edit.groupDrawings(0, [0, 1, 2], 'G');
	const sheet = book.sheets[0]!;
	expect(canReorderGroupChild(sheet.drawings[0], [0], -1)).toBe(false);
	expect(edit.reorderGroupChild(0, 0, [0], 1)).toEqual([1]);
	expect(shapeOf(sheet.drawings[0])?.children?.map((child) => child.kind)).toEqual([
		'picture',
		'shape',
		'graphicFrame',
	]);
	const loaded = await reopen(book);
	expect(shapeOf(loaded.sheets[0]?.drawings[0])?.children?.map((c: ShapeNode) => c.kind)).toEqual([
		'picture',
		'shape',
		'graphicFrame',
	]);
	// A group read from a file reorders in its own markup.
	const second = createEditSession(loaded, { recalc: false });
	expect(second.reorderGroupChild(0, 0, [2], -1)).toEqual([1]);
	const again = await reopen(loaded);
	expect(shapeOf(again.sheets[0]?.drawings[0])?.children?.map((c: ShapeNode) => c.kind)).toEqual([
		'picture',
		'graphicFrame',
		'shape',
	]);
	expect(second.undo()).toBe(true);
	expect(shapeOf(loaded.sheets[0]?.drawings[0])?.children?.map((c) => c.kind)).toEqual([
		'picture',
		'shape',
		'graphicFrame',
	]);
});

it('ungroups an Excel-saved nested group on 14.5 pt rows keeping circles round', async () => {
	// excel-nested-group.xlsx: Excel's GB(GA(Rect, Oval, Pic), Text) turned 330 degrees, flipped.
	const { readFileSync } = await import('node:fs');
	const path = await import('node:path');
	const bytes = readFileSync(
		path.join(import.meta.dirname, '..', '__fixtures__', 'drawings', 'excel-nested-group.xlsx'),
	);
	const book = await loadXlsx(new Uint8Array(bytes));
	const edit = createEditSession(book, { recalc: false });
	expect(edit.ungroupDrawing(0, 0)).toEqual([0, 1]);
	expect(edit.ungroupDrawing(0, 0)).toHaveLength(3);
	const [rect, oval, pic, text] = book.sheets[0]!.drawings;
	// Excel (COM) reports Oval 60 x 60, Rect 80 x 40, Pic 60 x 30, Text 90 x 30 points.
	expect(boxOf(book, oval)).toMatchObject({ w: 60, h: 60 });
	expect(boxOf(book, rect)).toMatchObject({ w: 80, h: 40 });
	expect(boxOf(book, pic)).toMatchObject({ w: 60, h: 30 });
	expect(boxOf(book, text)).toMatchObject({ w: 90, h: 30 });
	expect(shapeOf(oval)).toMatchObject({ rotation: 330, flipH: true });
	expect(shapeOf(rect)?.rotation).toBe(310);
	// Left edges do not depend on row heights.
	expect(boxOf(book, oval).x).toBeCloseTo(114.9, 0);
	expect(boxOf(book, text).x).toBeCloseTo(32.1, 0);
});

it('numbers groups (Group N) and regroups after undo and redo of Ungroup', () => {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	for (const [row, preset] of [
		[1, 'rect'],
		[5, 'ellipse'],
	] as const)
		edit.addShape(
			0,
			{ from: { row, col: 1, rowOffset: 0, colOffset: 0 }, ext: { cx: 900000, cy: 500000 } },
			{ kind: 'preset', preset, name: preset },
		);
	const sheet = book.sheets[0]!;
	edit.groupDrawings(0, [0, 1], nextGroupName(sheet, 'Group'));
	expect(shapeOf(sheet.drawings[0])?.name).toBe('Group 1');
	const lifted = edit.ungroupDrawing(0, 0);
	expect(canRegroupDrawings(book, 0, lifted)).toBe(true);
	edit.undo();
	edit.redo();
	expect(canRegroupDrawings(book, 0, lifted)).toBe(true);
	edit.regroupDrawings(0, lifted);
	expect(shapeOf(sheet.drawings[0])?.name).toBe('Group 1');
});
