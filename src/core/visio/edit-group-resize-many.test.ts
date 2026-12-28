import { readFile } from 'node:fs/promises';
import { afterEach, expect, it, vi } from 'vitest';
import { editVsdx } from './edit';
import type { VisioEdit } from './edit-commands';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';

afterEach(() => vi.restoreAllMocks());

const pageId = '0';
const drawing = await readFile(
	new URL('./__fixtures__/straight-glue-native.vsdx', import.meta.url),
);
const ids = (count: number) =>
	Array.from({ length: count }, (_, at) => [1, 2, 3].map((part) => String(1000 + at * 3 + part)));
const groups = (count: number): VisioEdit[] =>
	ids(count).flatMap(([a, b, group], at): VisioEdit[] => [
		...[a!, b!].map((shapeId, side): VisioEdit => ({
			type: 'create-rectangle',
			shapeId,
			pageId,
			x: at * 3 + 1 + side * 1.2,
			y: 1,
			width: 1,
			height: 1,
		})),
		{ type: 'group-shapes', shapeId: group!, pageId, memberIds: [a!, b!] },
	]);
const resizes = (count: number): VisioEdit[] =>
	ids(count).map(([, , group]) => ({
		type: 'resize-shape',
		pageId,
		shapeId: group!,
		width: 2.5,
		height: 1.2,
		anchor: { x: 0, y: 0 },
	}));

it('proves the resizes of several groups once, not once for each', async () => {
	// Every step of an edit asks the clock, so its calls count the work of a computer of any speed.
	const work = async (count: number) => {
		const { bytes } = await editVsdx(drawing, groups(count));
		const clock = vi.spyOn(Date, 'now');
		const result = await editVsdx(bytes, resizes(count));
		const calls = clock.mock.calls.length;
		clock.mockRestore();
		return { calls, result };
	};
	const one = await work(1);
	const eight = await work(8);
	expect(eight.calls).toBeLessThan(one.calls * 1.6);
	const { shapes } = (await parseVsdx(eight.result.bytes)).pages[0]!;
	for (const [, , group] of ids(8))
		expect(shapes.find(({ id }) => id === group)).toMatchObject({ width: 2.5, height: 1.2 });
}, 60_000);

it('gives the same file as resizing the groups one after another', async () => {
	let { bytes } = await editVsdx(drawing, groups(3));
	const together = (await editVsdx(bytes, resizes(3))).bytes;
	for (const resize of resizes(3)) bytes = (await editVsdx(bytes, [resize])).bytes;
	const geometry = async (file: Uint8Array) => (await parseVsdx(file)).pages[0]!.shapes;
	expect(await geometry(together)).toEqual(await geometry(bytes));
}, 60_000);

it('refuses the resize of a new group for a member whose style reads its size', async () => {
	const box = (id: string, x: number, attributes = '') =>
		shape(
			id,
			cell('Width', 1) +
				cell('Height', 1) +
				cell('PinX', x) +
				cell('PinY', 2) +
				cell('LocPinX', 0.5, 'Width*0.5') +
				cell('LocPinY', 0.5, 'Height*0.5') +
				cell('Angle', 0) +
				rectangle,
			`Type="Shape" ${attributes}`,
		);
	const source = (attributes: string) =>
		fixture({
			document: `<StyleSheets><StyleSheet ID="42">${cell('TxtWidth', 2, 'Width*2')}</StyleSheet></StyleSheets>`,
			pages: [
				{
					id: pageId,
					contents: `<Shapes>${box('1', 1)}${box('2', 2)}${box('3', 5)}${box('4', 6, attributes)}</Shapes>`,
				},
			],
		});
	const edits: VisioEdit[] = [
		{ type: 'group-shapes', pageId, shapeId: '8', memberIds: ['1', '2'] },
		{ type: 'group-shapes', pageId, shapeId: '9', memberIds: ['3', '4'] },
		...['8', '9'].map((shapeId): VisioEdit => ({
			type: 'resize-shape',
			pageId,
			shapeId,
			width: 3,
			height: 2,
			anchor: { x: 0, y: 0 },
		})),
	];
	await expect(editVsdx(await source(''), edits)).resolves.toHaveProperty('bytes');
	await expect(editVsdx(await source('TextStyle="42"'), edits)).rejects.toMatchObject({
		code: 'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY',
	});
});
