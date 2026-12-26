import JSZip from 'jszip';
import { expect, it, describe } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { visioPointGlue } from './edit-connector-glue';
import type { VisioPage, VisioShape } from './model';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { shapeChain } from './edit-connector-world';
import { attribute, children } from './sheet';
import {
	BOX_LINE,
	c,
	DOUBLE_LINE,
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

/** The points a shape is drawn through on the page, whatever groups it sits in. */
function drawn(page: VisioPage, id: string): number[][] {
	const find = (shapes: readonly VisioShape[], trail: VisioShape[]): VisioShape[] | undefined => {
		for (const item of shapes) {
			const found = item.id === id ? [...trail, item] : find(item.children, [...trail, item]);
			if (found) return found;
		}
		return undefined;
	};
	const chain = find(page.shapes, [])!;
	return chain.at(-1)!.geometry.flatMap(({ path }) =>
		[...path.matchAll(/[ML]\s*([-\d.eE+]+)[\s,]+([-\d.eE+]+)/g)].map((match) => {
			let point = [Number(match[1]), Number(match[2])];
			for (const { transform: m } of [...chain].reverse())
				point = [
					m[0] * point[0]! + m[2] * point[1]! + m[4],
					m[1] * point[0]! + m[3] * point[1]! + m[5],
				];
			return point;
		}),
	);
}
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
		const before = drawn(await model(bytes), '3');
		const { id, bytes: grouped } = await group(bytes);
		near(drawn(await model(grouped), '3'), before);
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
		near(drawn(await model(moved), '3'), shifted);
		const loose = await ungroup(moved, id);
		near(drawn(await model(loose), '3'), shifted);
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
		const quarter = drawn(await model(bytes), '3').map(([x, y]) => [
			at.pinX - (y! - at.pinY),
			at.pinY + (x! - at.pinX),
		]);
		near(drawn(await model(turned), '3'), quarter);
		const loose = drawn(await model(await ungroup(turned, id)), '3');
		// The box form names its corners from the lower left, so its path may run the other way.
		near(loose, quarter);
	});
});

it('follows a shape outside the group it is glued to', async () => {
	const { bytes } = await group(await lineDrawing(FORMS[0]![1]), ['1', '3']);
	const moved = await run(bytes, { type: 'move-shape', ...PAGE, shapeId: '2', x: 6, y: 7 });
	const points = drawn(await model(moved), '3');
	near(points, [
		[2.5, 6],
		[5.5, 7],
	]);
});

it('does not let an uneven double line out of a flipped group mirrored', async () => {
	const bytes = await lineDrawing({
		master: UNEVEN,
		...free(turnedLine(0.05, 0)),
	});
	const { id, bytes: grouped } = await group(bytes);
	// Written in the file: this editor does not flip a group that holds stencil shapes.
	const zip = await JSZip.loadAsync(grouped);
	const xml = await zip.file(PART)!.async('string');
	const at = xml.indexOf(`<Shape ID="${id}"`);
	const own = xml.slice(at).replace('<Cell N="FlipX" V="0"', '<Cell N="FlipX" V="1"');
	expect(own).not.toBe(xml.slice(at));
	zip.file(PART, xml.slice(0, at) + own);
	const flipped = await zip.generateAsync({ type: 'uint8array' });
	await expect(ungroup(flipped, id)).rejects.toMatchObject({ code: 'UNSUPPORTED_GROUP_EDIT' });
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
