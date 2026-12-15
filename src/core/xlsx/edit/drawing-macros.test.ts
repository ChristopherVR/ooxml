import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import {
	createEditSession,
	createWorkbook,
	drawingMacro,
	groupDrawingMacros,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
	shapeSvg,
	type ShapeNode,
} from '../index';
import { chartOf, setup } from '../pivot/chart-test-support';

it('places the action on a horizontal connector inside the rotated group', () => {
	const frame = { x: 0, y: 0, width: 120, height: 60 };
	const line: ShapeNode = {
		kind: 'connector',
		geometry: 'line',
		frame: { x: 10, y: 12, width: 80, height: 0 },
	};
	const group: ShapeNode = {
		kind: 'group',
		geometry: 'rect',
		frame,
		childFrame: frame,
		children: [line],
		rotation: 90,
	};
	const svg = shapeSvg(group, 120, 60, { actionSlots: new Map([[line, 0]]) });
	expect(svg).toContain('rotate(90 60 30)');
	expect(svg).toContain('data-drawing-action="0" x="10" y="9" width="80" height="6"');
	expect(shapeSvg(group, 120, 60)).not.toContain('data-drawing-action');
});

async function grouped() {
	const book = createWorkbook();
	const edit = createEditSession(book);
	for (const row of [1, 5])
		edit.addShape(0, pictureAnchorAt({ row, col: 1 }, 120, 60), {
			kind: 'preset',
			preset: 'rect',
			name: 'Shape ' + row,
		});
	edit.addImage(
		0,
		encodePng(1, 1, Uint8Array.of(24, 77, 127)),
		'image/png',
		pictureAnchorAt({ row: 9, col: 1 }, 120, 60),
		'Image',
	);
	edit.assignDrawingMacro(0, 0, 'Module1.MarkBox');
	edit.assignDrawingMacro(0, 2, 'Module1.MarkImage');
	edit.groupDrawings(0, [0, 1], 'Inner');
	edit.groupDrawings(0, [0, 1], 'Outer');
	expect([...groupDrawingMacros(book.sheets[0]!.drawings[0]!).values()]).toEqual([
		'Module1.MarkBox',
		'Module1.MarkImage',
	]);
	return loadXlsx(await saveXlsx(book));
}

it('keeps each local assignment on its own nested shape or picture through group edits', async () => {
	const book = await grouped();
	const edit = createEditSession(book);
	const sheet = book.sheets[0]!;
	expect(
		[...groupDrawingMacros(sheet.drawings[0]!)].map(([node, name]) => [node.kind, name]),
	).toEqual([
		['shape', 'Module1.MarkBox'],
		['picture', 'Module1.MarkImage'],
	]);
	const indices = edit.ungroupDrawing(0, 0);
	expect([...groupDrawingMacros(sheet.drawings[0]!).values()]).toEqual(['Module1.MarkBox']);
	expect(drawingMacro(sheet.drawings[1]!)).toBe('Module1.MarkImage');
	edit.regroupDrawings(0, indices);
	const saved = await loadXlsx(await saveXlsx(book));
	expect([...groupDrawingMacros(saved.sheets[0]!.drawings[0]!).values()]).toEqual([
		'Module1.MarkBox',
		'Module1.MarkImage',
	]);
});

it('rejects an external group member and never infers an action from a caption', async () => {
	const drawing = (await grouped()).sheets[0]!.drawings[0]!;
	if (drawing.kind !== 'unsupported' || !drawing.sourceXml) throw new Error('Missing group');
	drawing.sourceXml = drawing.sourceXml.replace('[0]!Module1.MarkBox', '[1]!Module1.MarkBox');
	expect([...groupDrawingMacros(drawing).values()]).toEqual(['Module1.MarkImage']);
	drawing.shape!.children!.reverse();
	expect(groupDrawingMacros(drawing).size).toBe(0);
});

it('keeps the local PivotChart action on refresh and removes it independently of the field buttons', async () => {
	const { book, edit, name } = setup();
	edit.assignDrawingMacro(2, 0, 'Module1.MarkChart');
	edit.refreshPivotTable(1, name);
	const reopened = await loadXlsx(await saveXlsx(book));
	expect(drawingMacro(chartOf(reopened))).toBe('Module1.MarkChart');
	const session = createEditSession(reopened);
	session.assignDrawingMacro(2, 0, null);
	expect(drawingMacro(chartOf(reopened))).toBe('');
	session.undo();
	expect(drawingMacro(chartOf(reopened))).toBe('Module1.MarkChart');
	session.redo();
	const saved = chartOf(await loadXlsx(await saveXlsx(reopened)));
	expect(drawingMacro(saved)).toBe('');
	expect(saved.chartSpace?.pivotSource?.name).toContain(name);
});
