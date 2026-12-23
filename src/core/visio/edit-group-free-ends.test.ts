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
import { visioResizeShape } from './ui/shape-resize';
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
	// How Visio scales the free end was not recorded, so the group offers no resize.
	expect(visioResizeShape(page, group.id)).toBeUndefined();
	await expect(
		run(grouped, [
			{
				type: 'resize-shape',
				...PAGE,
				shapeId: group.id,
				width: 9,
				height: 8,
				anchor: { x: 0.5, y: 0.5 },
			},
		]),
	).rejects.toMatchObject({ code: 'UNSUPPORTED_GROUP_EDIT' });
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
