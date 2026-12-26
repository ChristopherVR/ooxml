import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { cells, numeric } from './edit-geometry-cells';
import { pagePoint, shapeChain, worldFrame } from './edit-connector-world';
import { effectiveCells, stencilTemplate } from './edit-stencil-connector';
import type { VisioShape } from './model';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { visioGroupCommand, visioUngroupCommand } from './ui/shape-group';
import { visioMovementShape } from './ui/shape-move';
import { visioResizeFrame, visioResizeShape } from './ui/shape-resize';
import { visioRotationShape } from './ui/shape-rotation';

const PAGE = { pageId: '0' };
const PART = 'visio/pages/page1.xml';
const run = async (bytes: Uint8Array, edits: VisioEdit[]) => (await editVsdx(bytes, edits)).bytes;
const model = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;

/** The ends of a line on the page, whatever groups it sits in. */
async function ends(bytes: Uint8Array, id: string): Promise<number[]> {
	const root = await (await VisioPackage.open(bytes)).readXml(PART);
	const chain = shapeChain(root, id)!;
	const line = chain.at(-1)!;
	const local = stencilTemplate(line) ? effectiveCells(line) : cells(line);
	const parents = chain.slice(0, -1);
	const frame = parents.length ? worldFrame(parents).transform : ([1, 0, 0, 1, 0, 0] as const);
	return ['Begin', 'End'].flatMap((end) => {
		const at = pagePoint([...frame] as Parameters<typeof pagePoint>[0], {
			x: numeric(local.get(`${end}X`)),
			y: numeric(local.get(`${end}Y`)),
		});
		return [at.x, at.y];
	});
}
const near = (actual: readonly number[], expected: readonly number[]) => {
	expect(actual).toHaveLength(expected.length);
	actual.forEach((value, index) => expect(value).toBeCloseTo(expected[index]!, 6));
};

/** Two shapes, a line glued to nothing and one glued to the first shape only. */
const drawing = async () =>
	run(await createVsdx(), [
		{ type: 'create-rectangle', ...PAGE, shapeId: '1', x: 2, y: 2, width: 1, height: 1 },
		{ type: 'create-rectangle', ...PAGE, shapeId: '2', x: 6, y: 5, width: 1, height: 1 },
		{
			type: 'create-line',
			...PAGE,
			shapeId: '3',
			beginX: 3,
			beginY: 4,
			endX: 5,
			endY: 3,
		},
		{
			type: 'create-line',
			...PAGE,
			shapeId: '4',
			beginX: 2,
			beginY: 2,
			endX: 4,
			endY: 1,
			route: 'straight',
			connect: { begin: '1' },
		},
	]);

it('groups lines with free ends, moves the group and lets them go in place', async () => {
	const bytes = await drawing();
	const before = [await ends(bytes, '3'), await ends(bytes, '4')];
	const command = visioGroupCommand(await model(bytes), ['1', '2', '3', '4'])!;
	expect(command.memberIds).toEqual(['1', '2', '3', '4']);
	const grouped = await run(bytes, [command]);
	near(await ends(grouped, '3'), before[0]!);
	near(await ends(grouped, '4'), before[1]!);
	const page = await model(grouped);
	const group = page.shapes.find((shape) => shape.id === command.shapeId)!;
	expect(visioMovementShape(page, group.id)?.id).toBe(group.id);
	expect(visioRotationShape(page, group.id)?.id).toBe(group.id);
	// Visio 16.0 scales free ends proportionally with the group's width and height.
	expect(visioResizeShape(page, group.id)?.id).toBe(group.id);
	const frame = visioResizeFrame(group, group, { x: 0, y: 0 })!;
	const oldW = frame.width;
	const oldH = frame.height;
	const resized = await run(grouped, [
		{
			type: 'resize-shape',
			...PAGE,
			shapeId: group.id,
			width: oldW * 2,
			height: oldH * 1.5,
			anchor: { x: 0, y: 0 },
		},
	]);
	const originX = frame.pinX - oldW / 2;
	const originY = frame.pinY - oldH / 2;
	const scalePt = (x: number, y: number) => [
		originX + (x - originX) * 2,
		originY + (y - originY) * 1.5,
	];
	// Line 3 has two free ends: both scale proportionally with the group.
	near(await ends(resized, '3'), [
		...scalePt(before[0]![0]!, before[0]![1]!),
		...scalePt(before[0]![2]!, before[0]![3]!),
	]);
	// Line 4's free end scales proportionally while its glued begin end follows shape 1.
	const after4 = await ends(resized, '4');
	near(after4.slice(2), scalePt(before[1]![2]!, before[1]![3]!));
	const { pinX, pinY } = group.rotation!;
	const moved = await run(grouped, [
		{ type: 'move-shape', ...PAGE, shapeId: group.id, x: pinX + 1, y: pinY + 2 },
	]);
	const shifted = before.map((line) => line.map((value, index) => value + (index % 2 ? 2 : 1)));
	near(await ends(moved, '3'), shifted[0]!);
	near(await ends(moved, '4'), shifted[1]!);
	const loose = await run(moved, [visioUngroupCommand(await model(moved), [group.id])!]);
	near(await ends(loose, '3'), shifted[0]!);
	near(await ends(loose, '4'), shifted[1]!);
	expect((await model(loose)).connectors).toHaveLength(1);
});

it('groups collinear horizontal or vertical lines with zero-height or zero-width group boxes', async () => {
	// Visio 16.0 COM: two lines at Y=2 (1..3 and 4..6) produce Width=5, Height=0, PinX=3.5, PinY=2.
	const horiz = await run(await createVsdx(), [
		{ type: 'create-line', ...PAGE, shapeId: '1', beginX: 1, beginY: 2, endX: 3, endY: 2 },
		{ type: 'create-line', ...PAGE, shapeId: '2', beginX: 4, beginY: 2, endX: 6, endY: 2 },
	]);
	const hCmd = visioGroupCommand(await model(horiz), ['1', '2'])!;
	expect(hCmd.memberIds).toEqual(['1', '2']);
	const hGrouped = await run(horiz, [hCmd]);
	const hGroup = (await model(hGrouped)).shapes.find((s) => s.id === hCmd.shapeId)!;
	expect(hGroup.width).toBeCloseTo(5, 6);
	expect(hGroup.height).toBeCloseTo(0, 6);
	expect(hGroup.rotation?.pinX).toBeCloseTo(3.5, 6);
	expect(hGroup.rotation?.pinY).toBeCloseTo(2, 6);
	near(await ends(hGrouped, '1'), [1, 2, 3, 2]);
	near(await ends(hGrouped, '2'), [4, 2, 6, 2]);
	const hMoved = await run(hGrouped, [
		{ type: 'move-shape', ...PAGE, shapeId: hCmd.shapeId, x: 4.5, y: 4 },
	]);
	near(await ends(hMoved, '1'), [2, 4, 4, 4]);
	near(await ends(hMoved, '2'), [5, 4, 7, 4]);
	const hLoose = await run(hMoved, [visioUngroupCommand(await model(hMoved), [hCmd.shapeId])!]);
	near(await ends(hLoose, '1'), [2, 4, 4, 4]);
	near(await ends(hLoose, '2'), [5, 4, 7, 4]);

	// Visio 16.0 COM: two lines at X=3 (1..3 and 4..6) produce Width=0, Height=5, PinX=3, PinY=3.5.
	const vert = await run(await createVsdx(), [
		{ type: 'create-line', ...PAGE, shapeId: '1', beginX: 3, beginY: 1, endX: 3, endY: 3 },
		{ type: 'create-line', ...PAGE, shapeId: '2', beginX: 3, beginY: 4, endX: 3, endY: 6 },
	]);
	const vCmd = visioGroupCommand(await model(vert), ['1', '2'])!;
	expect(vCmd.memberIds).toEqual(['1', '2']);
	const vGrouped = await run(vert, [vCmd]);
	const vGroup = (await model(vGrouped)).shapes.find((s) => s.id === vCmd.shapeId)!;
	expect(vGroup.width).toBeCloseTo(0, 6);
	expect(vGroup.height).toBeCloseTo(5, 6);
	expect(vGroup.rotation?.pinX).toBeCloseTo(3, 6);
	expect(vGroup.rotation?.pinY).toBeCloseTo(3.5, 6);
	near(await ends(vGrouped, '1'), [3, 1, 3, 3]);
	near(await ends(vGrouped, '2'), [3, 4, 3, 6]);
});

it('turns free ends with their group and keeps them there when it is ungrouped', async () => {
	const bytes = await drawing();
	const command = visioGroupCommand(await model(bytes), ['1', '2', '3', '4'])!;
	const grouped = await run(bytes, [command]);
	const { pinX, pinY } = (await model(grouped)).shapes.find(
		(s) => s.id === command.shapeId,
	)!.rotation!;
	const turned = await run(grouped, [
		{ type: 'rotate-shape', ...PAGE, shapeId: command.shapeId, angle: Math.PI / 2 },
	]);
	const quarter = ([x, y]: number[]) => [pinX - (y! - pinY), pinY + (x! - pinX)];
	const free = await ends(bytes, '3');
	const expected = [...quarter(free.slice(0, 2)), ...quarter(free.slice(2))];
	near(await ends(turned, '3'), expected);
	// The free end turns with the group; the glued one is where the shape's side is now.
	near((await ends(turned, '4')).slice(2), quarter((await ends(bytes, '4')).slice(2)));
	const glued = await ends(turned, '4');
	const loose = await run(turned, [visioUngroupCommand(await model(turned), [command.shapeId])!]);
	near(await ends(loose, '3'), expected);
	near(await ends(loose, '4'), glued);
});

it('refuses a line whose free end is computed from another cell', async () => {
	const zip = await JSZip.loadAsync(await drawing());
	const xml = await zip.file(PART)!.async('string');
	const computed = xml.replace(
		/(<Shape ID="3"[^]*?<Cell N="EndX" V="5")/,
		'$1 F="Sheet.2!Width*5"',
	);
	expect(computed).not.toBe(xml);
	zip.file(PART, computed);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	await expect(
		run(bytes, [{ type: 'group-shapes', ...PAGE, shapeId: '9', memberIds: ['1', '3'] }]),
	).rejects.toMatchObject({ code: 'UNSUPPORTED_GROUP_EDIT' });
});

const placed = (shapes: readonly VisioShape[], id: string): VisioShape =>
	shapes.find((shape) => shape.id === id)!;

it('lets stencil shapes out of a turned group where they are drawn', async () => {
	const drawn = await run(await createVsdx(), [
		{
			type: 'drop-stencil-master',
			...PAGE,
			shapeId: '1',
			master: 'flowchart-process',
			x: 2,
			y: 2,
		},
		{ type: 'create-rectangle', ...PAGE, shapeId: '2', x: 6, y: 5, width: 1, height: 2 },
	]);
	const command = visioGroupCommand(await model(drawn), ['1', '2'])!;
	const grouped = await run(drawn, [command]);
	const turned = await run(grouped, [
		{ type: 'rotate-shape', ...PAGE, shapeId: command.shapeId, angle: Math.PI / 6 },
	]);
	const page = await model(turned);
	const group = placed(page.shapes, command.shapeId);
	const [a, b, c, d, e, f] = group.transform;
	const ungroup = visioUngroupCommand(page, [group.id])!;
	const loose = await model(await run(turned, [ungroup]));
	for (const id of ['1', '2']) {
		const inside = placed(group.children, id).transform;
		const outside = placed(loose.shapes, id);
		near(outside.transform, [
			a * inside[0] + c * inside[1],
			b * inside[0] + d * inside[1],
			a * inside[2] + c * inside[3],
			b * inside[2] + d * inside[3],
			a * inside[4] + c * inside[5] + e,
			b * inside[4] + d * inside[5] + f,
		]);
	}
	// It stays an instance of its master.
	expect(placed(loose.shapes, '1').masterId).toBe(placed(group.children, '1').masterId);
	expect(placed(loose.shapes, '1').rotation!.angle).toBeCloseTo(Math.PI / 6);
});

/** The own cells and rows of a shape on the page, as text. */
async function shapeXml(bytes: Uint8Array, id: string): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file(PART)!.async('string');
	const start = xml.indexOf(`<Shape ID="${id}"`);
	return xml.slice(start, xml.indexOf('</Shape>', start));
}

it.each([
	['turned', { Angle: 0.5 }],
	['flipped and turned', { FlipX: 1, Angle: 0.5 }],
	['flipped both ways and turned', { FlipX: 1, FlipY: 1, Angle: -1 }],
])('leaves the connectors outside a group that is %s as they are', async (_, pose) => {
	const drawn = await run(await createVsdx(), [
		{ type: 'drop-stencil-master', ...PAGE, shapeId: '1', master: 'flowchart-process', x: 2, y: 2 },
		{ type: 'create-rectangle', ...PAGE, shapeId: '2', x: 6, y: 5, width: 1, height: 2 },
		{ type: 'create-rectangle', ...PAGE, shapeId: '3', x: 9, y: 2, width: 1, height: 1 },
	]);
	// Both shapes of the group are joined to one outside it.
	const joined = await run(drawn, [
		...(['1', '2'] as const).map((id): VisioEdit => ({
			type: 'create-line',
			...PAGE,
			shapeId: `1${id}`,
			beginX: 2,
			beginY: 2,
			endX: 9,
			endY: 2,
			route: 'right-angle',
			connect: { begin: id, end: '3' },
		})),
		{ type: 'rotate-shape', ...PAGE, shapeId: '1', angle: Math.PI / 9 },
	]);
	const command = visioGroupCommand(await model(joined), ['1', '2'])!;
	const zip = await JSZip.loadAsync(await run(joined, [command]));
	let xml = await zip.file(PART)!.async('string');
	// The pose is written in the file: this editor does not flip a group that holds stencil shapes.
	const start = xml.indexOf(`<Shape ID="${command.shapeId}"`);
	let own = xml.slice(start);
	for (const [name, value] of Object.entries(pose)) {
		const changed = own.replace(`<Cell N="${name}" V="0"`, `<Cell N="${name}" V="${value}"`);
		expect(changed).not.toBe(own);
		own = changed;
	}
	xml = xml.slice(0, start) + own;
	// A stencil shape locked against turning leaves the group all the same: nothing turns.
	const at = xml.indexOf('<Cell', xml.indexOf('<Shape ID="1"'));
	zip.file(PART, `${xml.slice(0, at)}<Cell N="LockRotate" V="1"/>${xml.slice(at)}`);
	const posed = await zip.generateAsync({ type: 'uint8array' });
	const pin = placed((await model(posed)).shapes, command.shapeId).rotation!;
	// A move lays the connectors out for that pose.
	const moved = await run(posed, [
		{ type: 'move-shape', ...PAGE, shapeId: command.shapeId, x: pin.pinX + 0.5, y: pin.pinY },
	]);
	const page = await model(moved);
	const group = placed(page.shapes, command.shapeId);
	const saved = await run(moved, [visioUngroupCommand(page, [group.id])!]);
	for (const id of ['11', '12']) expect(await shapeXml(saved, id)).toBe(await shapeXml(moved, id));
	const loose = await model(saved);
	expect(loose.connectors).toEqual(page.connectors);
	const [a, b, c, d, e, f] = group.transform;
	for (const id of ['1', '2']) {
		const inside = placed(group.children, id).transform;
		near(placed(loose.shapes, id).transform, [
			a * inside[0] + c * inside[1],
			b * inside[0] + d * inside[1],
			a * inside[2] + c * inside[3],
			b * inside[2] + d * inside[3],
			a * inside[4] + c * inside[5] + e,
			b * inside[4] + d * inside[5] + f,
		]);
	}
});

it('groups a connector glued to a shape outside the group, follows moves and ungroups cleanly', async () => {
	const drawn = await run(await createVsdx(), [
		{ type: 'create-rectangle', ...PAGE, shapeId: '1', x: 2, y: 2, width: 1, height: 1 },
		{ type: 'create-rectangle', ...PAGE, shapeId: '2', x: 6, y: 2, width: 1, height: 1 },
		{
			type: 'create-line',
			...PAGE,
			shapeId: '3',
			beginX: 2.5,
			beginY: 2,
			endX: 5.5,
			endY: 2,
			route: 'straight',
			connect: { begin: '1', end: '2' },
		},
	]);
	const before = await ends(drawn, '3');
	// Group shape 1 and connector 3, leaving shape 2 outside the group.
	const command = visioGroupCommand(await model(drawn), ['1', '3'])!;
	expect(command.memberIds).toEqual(['1', '3']);
	const grouped = await run(drawn, [command]);
	near(await ends(grouped, '3'), before);
	expect((await model(grouped)).connectors).toHaveLength(2);

	// Moving outer shape 2 updates connector 3's glued end inside the group.
	const movedOuter = await run(grouped, [
		{ type: 'move-shape', ...PAGE, shapeId: '2', x: 7, y: 4 },
	]);
	const afterOuter = await ends(movedOuter, '3');
	expect(afterOuter[2]).toBeGreaterThan(before[2]!);
	expect(afterOuter[3]).toBeGreaterThan(before[3]!);

	// Moving the group shifts shape 1 and updates connector 3's begin end while keeping end glued to shape 2.
	const group = placed((await model(movedOuter)).shapes, command.shapeId);
	const movedGroup = await run(movedOuter, [
		{
			type: 'move-shape',
			...PAGE,
			shapeId: group.id,
			x: group.rotation!.pinX,
			y: group.rotation!.pinY + 1,
		},
	]);
	const afterGroup = await ends(movedGroup, '3');
	expect(afterGroup[1]).toBeGreaterThan(afterOuter[1]!);

	// Ungrouping preserves connector 3's endpoints and glue to both shapes 1 and 2.
	const loose = await run(movedGroup, [visioUngroupCommand(await model(movedGroup), [group.id])!]);
	near(await ends(loose, '3'), afterGroup);
	expect((await model(loose)).connectors).toHaveLength(2);
});
