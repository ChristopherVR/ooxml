import JSZip from 'jszip';
import { expect, it, describe } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { visioPointGlue } from './edit-connector-glue';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { shapeChain } from './edit-connector-world';
import { attribute, children } from './sheet';
import {
	BOX_LINE,
	c,
	DOUBLE_LINE,
	drawnPoints,
	GLUED,
	lineDrawing,
	ROTATED_LINE,
	turnedLine,
} from './stencil-line-test-fixtures';
import { visioGroupCommand, visioUngroupCommand } from './ui/shape-group';
import { visioMovementShape } from './ui/shape-move';
import { visioResizeShape } from './ui/shape-resize';
import { visioRotationShape } from './ui/shape-rotation';

const PAGE = { pageId: '0' };
const PART = 'visio/pages/page1.xml';
const run = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;
const model = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;

const near = (actual: number[][], expected: number[][]) => {
	expect(actual).toHaveLength(expected.length);
	actual.flat().forEach((value, index) => expect(value).toBeCloseTo(expected.flat()[index]!, 6));
};
const own = async (bytes: Uint8Array, id = '3') => {
	const root = await (await VisioPackage.open(bytes)).readXml(PART);
	return new Map(
		children(shapeChain(root, id)!.at(-1), 'Cell').map((cell) => [
			attribute(cell, 'N'),
			{ v: Number(attribute(cell, 'V')), f: attribute(cell, 'F') },
		]),
	);
};

/** The rails at uneven distances, so that a mirrored drawing differs from the original. */
const UNEVEN = DOUBLE_LINE.replace(/Height\*0\.5-0\.05/g, 'Height*0.5').replace(
	/V="-0\.05[^"]*"/g,
	'V="0"',
);
const FORMS: [string, { master: string; connector: string }][] = [
	['box', { master: BOX_LINE(), connector: GLUED }],
	['turned box', { master: ROTATED_LINE, connector: turnedLine(0) }],
	['double line', { master: DOUBLE_LINE, connector: turnedLine(0.05, -0.05) }],
];
const free = (connector: string) => ({
	connector: connector.replace(/ F="[^"]*PNT[^"]*"/g, ''),
	connects: '',
});
const group = async (bytes: Uint8Array, ids = ['1', '2', '3']) => {
	const command = visioGroupCommand(await model(bytes), ids)!;
	expect(command?.memberIds).toEqual(ids);
	return { id: command.shapeId, bytes: await run(bytes, command) };
};
const pin = async (bytes: Uint8Array, id: string) =>
	(await model(bytes)).shapes.find((item) => item.id === id)!.rotation!;
const ungroup = async (bytes: Uint8Array, id: string) =>
	run(bytes, visioUngroupCommand(await model(bytes), [id])!);

describe.each(FORMS)('a stencil line drawn as a %s in a group', (_, form) => {
	it('is drawn where it was, moves with the group and comes out in place', async () => {
		const bytes = await lineDrawing(form);
		const before = drawnPoints(await model(bytes), '3');
		const { id, bytes: grouped } = await group(bytes);
		near(drawnPoints(await model(grouped), '3'), before);
		const cells = await own(grouped);
		// The ends are points of the group and the pin is still the master's formula of them.
		expect(cells.get('BeginX')!.f).toBe(visioPointGlue('1', 1));
		expect(cells.get('PinX')!.f).toBe('Inh');
		expect(cells.get('PinX')!.v).toBeCloseTo(
			(cells.get('BeginX')!.v + cells.get('EndX')!.v) / 2,
			9,
		);
		expect((await model(grouped)).connectors).toHaveLength(2);
		const { pinX, pinY } = await pin(grouped, id);
		const moved = await run(grouped, {
			type: 'move-shape',
			...PAGE,
			shapeId: id,
			x: pinX + 1,
			y: pinY + 2,
		});
		const shifted = before.map(([x, y]) => [x! + 1, y! + 2]);
		near(drawnPoints(await model(moved), '3'), shifted);
		const loose = await ungroup(moved, id);
		near(drawnPoints(await model(loose), '3'), shifted);
		expect((await model(loose)).connectors).toHaveLength(2);
		// Straight back out, the line has the values it started with.
		const back = await own(await ungroup(grouped, id));
		for (const [name, cell] of await own(bytes)) {
			expect(back.get(name)?.v, String(name)).toBeCloseTo(cell.v, 9);
			expect(back.get(name)?.f, String(name)).toBe(cell.f);
		}
	});

	it('scales free ends with the group and turns with it', async () => {
		const bytes = await lineDrawing({ ...form, ...free(form.connector) });
		const { id, bytes: grouped } = await group(bytes);
		const at = await pin(grouped, id);
		const page = await model(grouped);
		const box = page.shapes.find((item) => item.id === id)!;
		// The editor offers the same edits.
		for (const offered of [visioMovementShape, visioResizeShape, visioRotationShape])
			expect(offered(page, id)?.id).toBe(id);
		const resized = await run(grouped, {
			type: 'resize-shape',
			...PAGE,
			shapeId: id,
			width: box.width * 2,
			height: box.height * 2,
			anchor: { x: 0, y: 0 },
		});
		const cells = await own(resized);
		const start = await own(grouped);
		for (const name of ['BeginX', 'BeginY', 'EndX', 'EndY'])
			expect(cells.get(name)!.v).toBeCloseTo(start.get(name)!.v * 2, 9);
		expect(cells.get('PinX')!.v).toBeCloseTo(start.get('PinX')!.v * 2, 9);
		const turned = await run(grouped, {
			type: 'rotate-shape',
			...PAGE,
			shapeId: id,
			angle: Math.PI / 2,
		});
		const quarter = drawnPoints(await model(bytes), '3').map(([x, y]) => [
			at.pinX - (y! - at.pinY),
			at.pinY + (x! - at.pinX),
		]);
		near(drawnPoints(await model(turned), '3'), quarter);
		const loose = drawnPoints(await model(await ungroup(turned, id)), '3');
		// The box form names its corners from the lower left, so its path may run the other way.
		near(loose, quarter);
	});
});

it('follows a shape outside the group it is glued to', async () => {
	const { bytes } = await group(await lineDrawing(FORMS[0]![1]), ['1', '3']);
	const moved = await run(bytes, { type: 'move-shape', ...PAGE, shapeId: '2', x: 6, y: 7 });
	const points = drawnPoints(await model(moved), '3');
	near(points, [
		[2.5, 6],
		[5.5, 7],
	]);
});

it('draws a line that leaves a flipped group by its master again, as Visio does', async () => {
	const bytes = await lineDrawing({
		master: UNEVEN,
		...free(turnedLine(0.05, 0)),
	});
	const { id, bytes: grouped } = await group(bytes);
	// Written in the file: this editor does not flip a group that holds stencil shapes.
	const zip = await JSZip.loadAsync(grouped);
	const xml = await zip.file(PART)!.async('string');
	const at = xml.indexOf(`<Shape ID="${id}"`);
	const turned = xml.slice(at).replace('<Cell N="FlipX" V="0"', '<Cell N="FlipX" V="1"');
	expect(turned).not.toBe(xml.slice(at));
	zip.file(PART, xml.slice(0, at) + turned);
	const flipped = await zip.generateAsync({ type: 'uint8array' });
	// Only the ends are mirrored: the rails keep their sides of the run (as a flipped Angled
	// connector in `__fixtures__/group-lines-native.json` keeps the side of its bend).
	const loose = await ungroup(flipped, id);
	const line = await own(loose);
	const start = await own(bytes);
	const { pinX } = await pin(grouped, id);
	expect(line.get('BeginX')!.v).toBeCloseTo(2 * pinX - start.get('BeginX')!.v, 9);
	expect(line.get('EndX')!.v).toBeCloseTo(2 * pinX - start.get('EndX')!.v, 9);
	for (const name of ['BeginY', 'EndY', 'Width'])
		expect(line.get(name)!.v).toBeCloseTo(start.get(name)!.v, 9);
	const rails = (points: number[][]) => {
		const [[ax, ay], [bx, by], [cx, cy]] = points as [number[], number[], number[]];
		return Math.sign((bx! - ax!) * (cy! - ay!) - (by! - ay!) * (cx! - ax!));
	};
	const before = drawnPoints(await model(bytes), '3');
	expect(before.length).toBeGreaterThan(2);
	expect(rails(drawnPoints(await model(loose), '3'))).toBe(rails(before));
});

it.each([
	['a pin of its own', BOX_LINE().replace(' F="GUARD((BeginX+EndX)/2)"', '')],
	['a pin that reads the page', BOX_LINE('GUARD((BeginX+EndX)/2)+ThePage!PageWidth*0')],
	['a protection against grouping', BOX_LINE() + c('LockGroup', 1)],
])('refuses a line whose master has %s and changes nothing', async (_, master) => {
	const bytes = await lineDrawing({ master, connector: GLUED });
	await expect(
		run(bytes, { type: 'group-shapes', ...PAGE, shapeId: '9', memberIds: ['1', '2', '3'] }),
	).rejects.toMatchObject({ code: expect.stringMatching(/^(UNSUPPORTED_|EDIT_)/) });
});
