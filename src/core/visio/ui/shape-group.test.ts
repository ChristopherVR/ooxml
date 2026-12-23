import { it, expect } from 'vitest';
import { parseVsdx } from '../parser';
import { editVsdx } from '../edit';
import { fixture } from '../test-fixtures';
import { createVsdx } from '../create-document';
import { visioGroupCommand, visioUngroupCommand, visioMovableGroup } from './shape-group';
import { visioMovementShape } from './shape-move';
import { visioResizeShape } from './shape-resize';

it('plans Group for two or more admissible top-level shapes in page order', async () => {
	const blank = await createVsdx();
	const pageId = (await parseVsdx(blank)).pages[0]!.id;
	const drawn = await editVsdx(blank, [
		{ type: 'create-rectangle', pageId, shapeId: '1', x: 1, y: 1, width: 1, height: 1 },
		{ type: 'create-ellipse', pageId, shapeId: '2', x: 3, y: 1, width: 1, height: 1 },
		{ type: 'create-line', pageId, shapeId: '3', beginX: 0, beginY: 0, endX: 1, endY: 1 },
	]);
	const page = (await parseVsdx(drawn.bytes)).pages[0]!;
	expect(visioGroupCommand(page, ['2', '1'])).toEqual({
		type: 'group-shapes',
		pageId,
		shapeId: '4',
		memberIds: ['1', '2'],
	});
	for (const ids of [['1'], ['1', '1'], ['1', '9']])
		expect(visioGroupCommand(page, ids)).toBeUndefined();
	// A line glued to nothing is grouped as the two points it joins.
	expect(visioGroupCommand(page, ['1', '3'])?.memberIds).toEqual(['1', '3']);
	expect(visioUngroupCommand(page, ['1'])).toBeUndefined();
	const grouped = await editVsdx(drawn.bytes, [visioGroupCommand(page, ['1', '2'])!]);
	const after = (await parseVsdx(grouped.bytes)).pages[0]!;
	expect(visioUngroupCommand(after, ['4'])).toEqual({
		type: 'ungroup-shape',
		pageId,
		shapeId: '4',
	});
	expect(visioUngroupCommand(after, ['4', '3'])).toBeUndefined();
	expect(visioMovableGroup(after, '4')).toBeDefined();
	expect(visioMovementShape(after, '4')).toBeDefined();
	expect(visioResizeShape(after, '4')).toBeDefined();
});

it('moves and ungroups a group that holds stencil shapes, unless a connector is glued to the group', async () => {
	const group = `<Shape ID="1" Type="Group"><Cell N="PinX" V="2"/><Cell N="PinY" V="2"/><Cell N="Width" V="2"/><Cell N="Height" V="2"/><Shapes><Shape ID="2" Type="Shape" Master="7"><Cell N="Width" V="1"/><Cell N="Height" V="1"/></Shape></Shapes></Shape>`;
	const page = (
		await parseVsdx(await fixture({ pages: [{ id: '0', contents: `<Shapes>${group}</Shapes>` }] }))
	).pages[0]!;
	// The stencil member stays an instance and moves with its group as one member.
	expect(visioMovableGroup(page, '1')).toBe(page.shapes[0]);
	expect(visioUngroupCommand(page, ['1'])).toEqual({
		type: 'ungroup-shape',
		pageId: '0',
		shapeId: '1',
	});
	page.connectors = [{ fromShapeId: '9', toShapeId: '2', fromCell: 'BeginX', toCell: 'PinX' }];
	// A connector from outside keeps its glue to the member, in or out of the group.
	expect(visioMovableGroup(page, '1')).toBeDefined();
	expect(visioUngroupCommand(page, ['1'])).toBeDefined();
	page.connectors = [{ fromShapeId: '9', toShapeId: '1', fromCell: 'BeginX', toCell: 'PinX' }];
	expect(visioUngroupCommand(page, ['1'])).toBeUndefined();
});

it('groups unglued stencil shapes and leaves a stencil group an instance', async () => {
	const stencil = (id: string, x: number) =>
		`<Shape ID="${id}" Type="Shape" Master="7"><Cell N="PinX" V="${x}"/><Cell N="PinY" V="2"/><Cell N="Width" V="1"/><Cell N="Height" V="1"/></Shape>`;
	const dropped = `<Shape ID="5" Type="Group" Master="8"><Cell N="PinX" V="6"/><Cell N="PinY" V="2"/><Cell N="Width" V="1"/><Cell N="Height" V="1"/><Shapes><Shape ID="6" Type="Shape" MasterShape="9"><Cell N="Width" V="1"/><Cell N="Height" V="1"/></Shape></Shapes></Shape>`;
	const page = (
		await parseVsdx(
			await fixture({
				pages: [
					{ id: '0', contents: `<Shapes>${stencil('1', 1)}${stencil('2', 3)}${dropped}</Shapes>` },
				],
			}),
		)
	).pages[0]!;
	expect(visioGroupCommand(page, ['1', '2'])?.memberIds).toEqual(['1', '2']);
	// A group dropped from a stencil is an instance: it is not moved or ungrouped as a group.
	expect(visioMovableGroup(page, '5')).toBeUndefined();
	expect(visioUngroupCommand(page, ['5'])).toBeUndefined();
	// A connector glued to a member stays outside; a shape that is itself glued stays out.
	page.connectors = [{ fromShapeId: '9', toShapeId: '1', fromCell: 'BeginX', toCell: 'PinX' }];
	expect(visioGroupCommand(page, ['1', '2'])).toBeDefined();
	page.connectors = [{ fromShapeId: '1', toShapeId: '9', fromCell: 'BeginX', toCell: 'PinX' }];
	expect(visioGroupCommand(page, ['1', '2'])).toBeUndefined();
});

it('does not offer Group for lines that together have no height or no width', async () => {
	const line = (shapeId: string, ends: [number, number, number, number]) => ({
		type: 'create-line' as const,
		pageId: '0',
		shapeId,
		beginX: ends[0],
		beginY: ends[1],
		endX: ends[2],
		endY: ends[3],
	});
	const drawn = await editVsdx(await createVsdx(), [
		line('1', [1, 2, 3, 2]),
		line('2', [4, 2, 6, 2]),
		line('3', [1, 3, 3, 3]),
		line('4', [8, 1, 8, 2]),
		line('5', [8, 4, 8, 6]),
	]);
	const page = (await parseVsdx(drawn.bytes)).pages[0]!;
	expect(visioGroupCommand(page, ['1', '2'])).toBeUndefined();
	expect(visioGroupCommand(page, ['4', '5'])).toBeUndefined();
	// Two parallel lines cover an area, and so does a row of lines with one across it.
	for (const ids of [
		['1', '3'],
		['1', '2', '4'],
	]) {
		const command = visioGroupCommand(page, ids)!;
		const grouped = (await parseVsdx((await editVsdx(drawn.bytes, [command])).bytes)).pages[0]!;
		expect(visioMovableGroup(grouped, command.shapeId)).toBeDefined();
	}
});
