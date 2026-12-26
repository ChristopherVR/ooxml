import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import reference from './__fixtures__/group-internal-connector.json';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { cells, numeric } from './edit-geometry-cells';
import { shapeChain, worldFrame } from './edit-connector-world';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { drawnPoints } from './stencil-line-test-fixtures';
import { visioMovementShape } from './ui/shape-move';
import { visioResizeShape } from './ui/shape-resize';
import { visioRotationShape } from './ui/shape-rotation';
import { visioGroupCommand, visioUngroupCommand } from './ui/shape-group';

// Captured by scripts/office/visio/record-visio-group-connector.ps1. The native page uses
// the same stencil and layer as the existing fixture, with the connector inside the group.
const pagePath = 'visio/pages/page1.xml';
const original = readFileSync(
	new URL('./__fixtures__/group-internal-connector.xml', import.meta.url),
	'utf8',
);
async function source(xml = original) {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL('./__fixtures__/group-glued-connector.vsdx', import.meta.url)),
	);
	zip.file(pagePath, xml);
	return zip.generateAsync({ type: 'uint8array' });
}

async function check(bytes: Uint8Array, expected: number[]) {
	const page = (await parseVsdx(bytes)).pages[0]!;
	expect(page.connectors.map((row) => [row.fromShapeId, row.fromCell, row.toShapeId])).toEqual([
		['3', 'EndX', '2'],
		['3', 'BeginX', '1'],
	]);
	expect(visioMovementShape(page, '4')?.id).toBe('4');
	expect(visioResizeShape(page, '4')?.id).toBe('4');
	expect(visioRotationShape(page, '4')?.id).toBe('4');
	const root = await (await VisioPackage.open(bytes)).readXml(pagePath);
	const line = shapeChain(root, '3')!;
	expect(line.map((shape) => attribute(shape, 'ID'))).toEqual(['4', '3']);
	const local = cells(line[1]!);
	const geometry = children(line[1], 'Section').find((row) => attribute(row, 'N') === 'Geometry');
	const bend = cells(children(geometry, 'Row').find((row) => attribute(row, 'IX') === '2')!);
	const actual = [
		...['BeginX', 'BeginY', 'EndX', 'EndY'].map((name) => numeric(local.get(name))),
		numeric(bend.get('X'), 0),
		numeric(bend.get('Y')),
		numeric(local.get('TxtPinX')),
		numeric(local.get('TxtPinY')),
	];
	for (const [index, value] of actual.entries()) expect(value).toBeCloseTo(expected[index]!, 6);
	expect(attribute(local.get('BegTrigger'), 'F')).toBe('_XFTRIGGER(Sheet.1!EventXFMod)');
	expect(attribute(local.get('EndTrigger'), 'F')).toBe('_XFTRIGGER(Sheet.2!EventXFMod)');
}
const group = { pageId: '0', shapeId: '4' };
const move: VisioEdit = { type: 'move-shape', ...group, x: 4, y: 6.5 };
const turn: VisioEdit = { type: 'rotate-shape', ...group, angle: 0.5 };
const resize: VisioEdit = {
	type: 'resize-shape',
	...group,
	width: 7,
	height: 4,
	anchor: { x: 0.5, y: 0.5 },
};
it('matches Visio 16 for a connector between two siblings through a move, turn and resize', async () => {
	let bytes: Uint8Array = await source();
	await check(bytes, reference.source);
	for (const [edit, measured] of [
		[move, reference.moved],
		[turn, reference.turned],
		[resize, reference.sized],
	] as const) {
		bytes = (await editVsdx(bytes, [edit])).bytes;
		await check(bytes, measured);
	}
});
it('keeps a connector inside its group and honours the endpoint and group locks', async () => {
	const broken = original
		.replace("ToSheet='2'", "ToSheet='4'")
		.replace('Sheet.2!EventXFMod', 'Sheet.4!EventXFMod');
	const page = (await parseVsdx(await source(broken))).pages[0]!;
	expect(visioMovementShape(page, '4')).toBeUndefined();
	await expect(editVsdx(await source(broken), [move])).rejects.toMatchObject({
		code: 'UNSUPPORTED_GROUP_EDIT',
	});
	const locked = original.replace(
		"<Cell N='BeginX'",
		"<Cell N='LockBegin' V='1'/><Cell N='BeginX'",
	);
	await expect(editVsdx(await source(locked), [turn])).rejects.toMatchObject({
		code: 'EDIT_PROTECTED_CELL',
	});
});

const text = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file(pagePath)!.async('string');
/** Page corners of every shape and the connector's page ends, whatever the shapes sit in. */
async function placed(bytes: Uint8Array) {
	const root = await (await VisioPackage.open(bytes)).readXml(pagePath);
	const at = (id: string, points: [string, string][]) => {
		const chain = shapeChain(root, id)!;
		const local = cells(chain.at(-1)!);
		const frames = id === '3' ? chain.slice(0, -1) : chain;
		const frame = frames.length ? worldFrame(frames).transform : [1, 0, 0, 1, 0, 0];
		return points.map(([x, y]) => {
			const px = Number.isNaN(Number(x)) ? numeric(local.get(x)) : Number(x),
				py = Number.isNaN(Number(y)) ? numeric(local.get(y)) : Number(y);
			return [
				frame[0]! * px + frame[2]! * py + frame[4]!,
				frame[1]! * px + frame[3]! * py + frame[5]!,
			].map((value) => Math.round(value * 1e6) / 1e6);
		});
	};
	return [
		...['1', '2'].map((id) =>
			at(id, [
				['0', '0'],
				['Width', 'Height'],
			]),
		),
		at('3', [
			['BeginX', 'BeginY'],
			['EndX', 'EndY'],
		]),
	];
}

it('ungroups a connector with its shapes and groups them again as Visio saved them', async () => {
	const saved = await source();
	const page = (await parseVsdx(saved)).pages[0]!;
	const before = await placed(saved);
	const ungrouped = (await editVsdx(saved, [visioUngroupCommand(page, ['4'])!])).bytes;
	expect(await placed(ungrouped)).toEqual(before);
	const loose = (await parseVsdx(ungrouped)).pages[0]!;
	expect(loose.shapes.map((shape) => shape.id)).toEqual(['1', '2', '3']);
	expect(loose.connectors).toHaveLength(2);
	const regroup = visioGroupCommand(loose, ['1', '2', '3'])!;
	const again = (await editVsdx(ungrouped, [regroup])).bytes;
	expect(await placed(again)).toEqual(before);
	// Every cell of the connector is what Visio wrote for it inside a group.
	const connector = (xml: string) =>
		/<Shape ID=["']3["'][^]*?<\/Shape>/.exec(xml)![0].replaceAll("'", '"');
	expect(connector(await text(again))).toBe(connector(original));
	// The new group is an ordinary one: its connector follows a move.
	const moved = (
		await editVsdx(again, [
			{ type: 'move-shape', pageId: '0', shapeId: regroup.shapeId, x: 5, y: 5 },
		])
	).bytes;
	expect((await placed(moved)).flat()).toEqual(before.flat().map(([x, y]) => [x! + 1, y! + 1.5]));
});

it('groups connectors drawn here and refuses one glued into another group', async () => {
	const blank = await createVsdx();
	const pageId = (await parseVsdx(blank)).pages[0]!.id;
	for (const route of ['straight', 'right-angle', 'curved'] as const) {
		const drawn = (
			await editVsdx(blank, [
				{ type: 'create-rectangle', pageId, shapeId: '1', x: 2, y: 2, width: 1, height: 1 },
				{ type: 'create-rectangle', pageId, shapeId: '2', x: 6, y: 5, width: 1, height: 1 },
				{
					type: 'create-line',
					pageId,
					shapeId: '3',
					beginX: 2,
					beginY: 2,
					endX: 6,
					endY: 5,
					route,
					connect: { begin: '1', end: '2' },
				},
				{ type: 'create-rectangle', pageId, shapeId: '4', x: 8, y: 2, width: 1, height: 1 },
			])
		).bytes;
		const before = await placed(drawn);
		const page = (await parseVsdx(drawn)).pages[0]!;
		// The connector may stay glued to a top-level shape outside the group.
		const partly = (await editVsdx(drawn, [visioGroupCommand(page, ['1', '3', '4'])!])).bytes;
		expect(await placed(partly)).toEqual(before);
		expect((await parseVsdx(partly)).pages[0]!.connectors).toHaveLength(2);
		// Not to one inside another group.
		const nested = (await editVsdx(drawn, [visioGroupCommand(page, ['2', '4'])!])).bytes;
		expect(visioGroupCommand((await parseVsdx(nested)).pages[0]!, ['1', '3'])).toBeUndefined();
		await expect(
			editVsdx(nested, [{ type: 'group-shapes', pageId, shapeId: '9', memberIds: ['1', '3'] }]),
		).rejects.toMatchObject({ code: 'UNSUPPORTED_GROUP_EDIT' });
		const grouped = (await editVsdx(drawn, [visioGroupCommand(page, ['1', '2', '3'])!])).bytes;
		expect(await placed(grouped)).toEqual(before);
		const inside = (await parseVsdx(grouped)).pages[0]!;
		const id = inside.shapes.find((shape) => shape.kind === 'group')!.id;
		expect(visioMovementShape(inside, id)?.id).toBe(id);
		expect(visioResizeShape(inside, id)?.id).toBe(id);
		// Turning and resizing the group keep the connector on its shapes.
		const edited = (
			await editVsdx(grouped, [
				{ type: 'rotate-shape', pageId, shapeId: id, angle: Math.PI / 2 },
				{
					type: 'resize-shape',
					pageId,
					shapeId: id,
					width: 10,
					height: 8,
					anchor: { x: 0.5, y: 0.5 },
				},
			])
		).bytes;
		const [first, second, ends] = await placed(edited);
		for (const [box, end] of [
			[first!, ends![0]!],
			[second!, ends![1]!],
		] as const)
			for (const axis of [0, 1]) {
				const range: number[] = [box[0]![axis]!, box[1]![axis]!].sort((a, b) => a - b);
				expect(end[axis]).toBeGreaterThanOrEqual(range[0]! - 1e-6);
				expect(end[axis]).toBeLessThanOrEqual(range[1]! + 1e-6);
			}
		const back = (await editVsdx(grouped, [visioUngroupCommand(inside, [id])!])).bytes;
		expect(await placed(back)).toEqual(before);
	}
});

it('groups and ungroups shapes while a connector outside stays glued to one', async () => {
	const saved = await source();
	const page = (await parseVsdx(saved)).pages[0]!;
	const loose = (await editVsdx(saved, [visioUngroupCommand(page, ['4'])!])).bytes;
	const before = await placed(loose);
	const added = (
		await editVsdx(loose, [
			{ type: 'create-rectangle', pageId: '0', shapeId: '7', x: 1, y: 6, width: 1, height: 1 },
		])
	).bytes;
	const command = visioGroupCommand((await parseVsdx(added)).pages[0]!, ['1', '7'])!;
	const grouped = (await editVsdx(added, [command])).bytes;
	expect(await placed(grouped)).toEqual(before);
	expect((await parseVsdx(grouped)).pages[0]!.connectors).toHaveLength(2);
	// Moving the group takes the glued end along.
	const moved = (
		await editVsdx(grouped, [
			{ type: 'move-shape', pageId: '0', shapeId: command.shapeId, x: 2, y: 7 },
		])
	).bytes;
	expect((await placed(moved))[2]![0]).not.toEqual(before[2]![0]);
	const inside = (await parseVsdx(grouped)).pages[0]!;
	const back = (await editVsdx(grouped, [visioUngroupCommand(inside, [command.shapeId])!])).bytes;
	expect(await placed(back)).toEqual(before);
});

it('ungroups a turned group with a straight connector, which stays on its shapes', async () => {
	const blank = await createVsdx();
	const pageId = (await parseVsdx(blank)).pages[0]!.id;
	const drawn = (
		await editVsdx(blank, [
			{ type: 'create-rectangle', pageId, shapeId: '1', x: 2, y: 2, width: 1, height: 1 },
			{ type: 'create-rectangle', pageId, shapeId: '2', x: 6, y: 5, width: 1, height: 1 },
			{
				type: 'create-line',
				pageId,
				shapeId: '3',
				beginX: 2,
				beginY: 2,
				endX: 6,
				endY: 5,
				route: 'straight',
				connect: { begin: '1', end: '2' },
			},
		])
	).bytes;
	const page = (await parseVsdx(drawn)).pages[0]!;
	const command = visioGroupCommand(page, ['1', '2', '3'])!;
	const turned = (
		await editVsdx(drawn, [
			command,
			{ type: 'rotate-shape', pageId, shapeId: command.shapeId, angle: Math.PI / 2 },
		])
	).bytes;
	const [first, second] = await placed(turned);
	const ungroup = visioUngroupCommand((await parseVsdx(turned)).pages[0]!, [command.shapeId])!;
	const loose = (await editVsdx(turned, [ungroup])).bytes;
	const [one, two, ends] = await placed(loose);
	expect([one, two]).toEqual([first, second]);
	for (const [box, end] of [
		[one!, ends![0]!],
		[two!, ends![1]!],
	] as const)
		for (const axis of [0, 1]) {
			const range = [box[0]![axis]!, box[1]![axis]!].sort((a, b) => a - b);
			expect(end[axis]).toBeGreaterThanOrEqual(range[0]! - 1e-6);
			expect(end[axis]).toBeLessThanOrEqual(range[1]! + 1e-6);
		}
	expect((await parseVsdx(loose)).pages[0]!.connectors).toHaveLength(2);
});

/** The connector's vertices on the page, whatever it sits in. */
const route = async (bytes: Uint8Array, id: string) =>
	drawnPoints((await parseVsdx(bytes)).pages[0]!, id);

it('keeps the route of a bent connector that leaves a turned group, as Visio had laid it out', async () => {
	const turned = (await editVsdx(await source(), [turn])).bytes;
	await check(turned, reference.turned);
	const before = await placed(turned);
	const command = visioUngroupCommand((await parseVsdx(turned)).pages[0]!, ['4'])!;
	const loose = (await editVsdx(turned, [command])).bytes;
	expect(await placed(loose)).toEqual(before);
	// The bend Visio 16 stored in the group's frame, seen from the page, is where the bend stays.
	const [cos, sin] = [Math.cos(0.5), Math.sin(0.5)];
	const root = await (await VisioPackage.open(turned)).readXml(pagePath);
	const frame = worldFrame(shapeChain(root, '4')!).transform;
	const [beginX, beginY, , , bendX, bendY] = reference.turned;
	const x = beginX! + bendX!,
		y = beginY! + bendY!;
	const [first, bend, last] = await route(loose, '3');
	expect(bend![0]).toBeCloseTo(cos * x - sin * y + frame[4], 5);
	expect(bend![1]).toBeCloseTo(sin * x + cos * y + frame[5], 5);
	// It leaves the first shape straight up and enters the second level.
	expect(bend![0]).toBeCloseTo(first![0]!, 9);
	expect(bend![1]).toBeCloseTo(last![1]!, 9);
	const page = (await parseVsdx(loose)).pages[0]!;
	expect(page.connectors).toHaveLength(2);
	// The connector is one of the page again: it follows its shapes.
	const { pinX, pinY } = page.shapes.find((shape) => shape.id === '2')!.rotation!;
	const moved = await editVsdx(loose, [
		{ type: 'move-shape', pageId: '0', shapeId: '2', x: pinX + 1, y: pinY },
	]);
	expect((await placed(moved.bytes))[2]![1]).not.toEqual(before[2]![1]);
});

it('keeps the route of a connector drawn here through a half turn', async () => {
	const blank = await createVsdx();
	const box = (shapeId: string, x: number, y: number): VisioEdit => ({
		type: 'create-rectangle',
		pageId: '0',
		shapeId,
		x,
		y,
		width: 1,
		height: 1,
	});
	const drawn = (
		await editVsdx(blank, [
			box('1', 2, 2),
			box('2', 6, 5),
			{
				type: 'create-line',
				pageId: '0',
				shapeId: '3',
				beginX: 2,
				beginY: 2,
				endX: 6,
				endY: 5,
				route: 'right-angle',
				connect: { begin: '1', end: '2' },
			},
		])
	).bytes;
	const command = visioGroupCommand((await parseVsdx(drawn)).pages[0]!, ['1', '2', '3'])!;
	const turned = (
		await editVsdx(drawn, [
			command,
			{ type: 'rotate-shape', pageId: '0', shapeId: command.shapeId, angle: Math.PI },
		])
	).bytes;
	const before = await route(turned, '3');
	expect(before.length).toBeGreaterThan(2);
	const ungroup = visioUngroupCommand((await parseVsdx(turned)).pages[0]!, [command.shapeId])!;
	const after = await route((await editVsdx(turned, [ungroup])).bytes, '3');
	expect(after).toHaveLength(before.length);
	for (const [index, point] of after.entries()) {
		expect(point[0]).toBeCloseTo(before[index]![0]!, 9);
		expect(point[1]).toBeCloseTo(before[index]![1]!, 9);
	}
});

it.each([
	[
		'whose bends do not run along the page',
		(xml: string) => {
			// The first angle in the page is the group's.
			return xml.replace("<Cell N='Angle' V='0'", "<Cell N='Angle' V='0.5'");
		},
	],
	[
		'with text',
		(xml: string) => xml.replace(/(<Shape ID='3'[^]*?)<\/Shape>/, '$1<Text>label</Text></Shape>'),
	],
])('will not ungroup a turned group that holds a bent connector %s', async (reason, change) => {
	let bytes: Uint8Array;
	if (reason === 'with text')
		bytes = (await editVsdx(await source(change(original)), [turn])).bytes;
	else {
		// Turned in the file without laying the connector out again.
		const xml = change(original);
		expect(xml).not.toBe(original);
		bytes = await source(xml);
	}
	expect(visioUngroupCommand((await parseVsdx(bytes)).pages[0]!, ['4'])).toBeUndefined();
	await expect(editVsdx(bytes, [{ type: 'ungroup-shape', ...group }])).rejects.toMatchObject({
		code: 'UNSUPPORTED_GROUP_EDIT',
	});
});
