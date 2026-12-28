import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';

const on = { pageId: '0' };
const box = (shapeId: string, x: number): VisioEdit => ({
	type: 'create-rectangle',
	...on,
	shapeId,
	x,
	y: 2,
	width: 1,
	height: 1,
});
const remove = (shapeId: string): VisioEdit => ({ type: 'delete-shape', ...on, shapeId });
const group: VisioEdit = { type: 'group-shapes', ...on, shapeId: '9', memberIds: ['1', '2'] };
const source = async () =>
	(await editVsdx(await createVsdx(), [box('1', 1), box('2', 3), box('3', 5), group])).bytes;
const page = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;

it('deletes a group between other edits of one batch, in the order given', async () => {
	const result = await editVsdx(await source(), [
		{ type: 'move-shape', ...on, shapeId: '3', x: 6, y: 4 },
		remove('9'),
		// The freed numbers can be taken again after the deletion.
		box('1', 2),
		{ type: 'replace-plain-text', ...on, shapeId: '1', text: 'New' },
	]);
	const { shapes } = await page(result.bytes);
	expect(shapes.map((shape) => [shape.id, shape.kind])).toEqual([
		['3', 'shape'],
		['1', 'shape'],
	]);
	expect(shapes[0]!.rotation).toMatchObject({ pinX: 6, pinY: 4 });
	expect(shapes[1]!.text.plainText).toBe('New');
	expect(new Set(result.changedParts).size).toBe(result.changedParts.length);
});

it('deletes a group that the same batch made', async () => {
	const loose = (await editVsdx(await createVsdx(), [box('1', 1), box('2', 3), box('3', 5)])).bytes;
	const { bytes } = await editVsdx(loose, [group, remove('9')]);
	expect((await page(bytes)).shapes.map((shape) => shape.id)).toEqual(['3']);
});

/** Page 4 of the recorded drawing: rectangles 1, 2 and 3, and Visio's Dynamic connector 4 glued to 1 and 2. */
const stencils = () =>
	new Uint8Array(readFileSync(new URL('./__fixtures__/group-glue-native.vsdx', import.meta.url)));
const there = { pageId: '4' };
const lift: VisioEdit = { type: 'move-shape', ...there, shapeId: '3', x: 3.5, y: 9 };
const bold: VisioEdit = { type: 'format-shape', ...there, shapeId: '3', lineWeight: 3 };
const drop = (shapeId: string): VisioEdit => ({ type: 'delete-shape', ...there, shapeId });
it.each([
	['a stencil shape', '4', 0],
	['a shape a stencil line is glued to', '1', 1],
])('deletes %s between other edits, as each of them alone does', async (_, id, glued) => {
	const result = await editVsdx(stencils(), [lift, drop(id), bold]);
	const after = (await parseVsdx(result.bytes)).pages.find((entry) => entry.id === '4')!;
	expect(after.shapes.map((shape) => shape.id)).toEqual(
		['1', '2', '3', '4'].filter((shape) => shape !== id),
	);
	expect(after.connectors).toHaveLength(glued);
	const moved = after.shapes.find((shape) => shape.id === '3')!;
	expect(moved.rotation).toMatchObject({ pinX: 3.5, pinY: 9 });
	expect(moved.style.lineWidth).toBeCloseTo(3 / 72, 6);
	let one: Uint8Array = stencils();
	for (const edit of [lift, drop(id), bold]) one = (await editVsdx(one, [edit])).bytes;
	expect((await parseVsdx(one)).pages.find((entry) => entry.id === '4')).toEqual(after);
});
it('refuses the whole batch when a stencil shape in it may not be deleted', async () => {
	const bytes = stencils();
	const locked = (
		await editVsdx(bytes, [
			{
				type: 'set-shape-protection',
				...there,
				shapeId: '4',
				locks: { delete: true },
			},
		])
	).bytes;
	await expect(editVsdx(locked, [lift, drop('4')])).rejects.toMatchObject({
		code: 'EDIT_PROTECTED_CELL',
	});
});

it('changes nothing when a later edit of the batch is refused', async () => {
	const bytes = await source();
	const before = bytes.slice();
	await expect(
		editVsdx(bytes, [remove('9'), { type: 'move-shape', ...on, shapeId: '2', x: 1, y: 1 }]),
	).rejects.toThrow();
	expect(bytes).toEqual(before);
});

it('keeps the whole batch within the time of one edit', async () => {
	await expect(
		editVsdx(await source(), [remove('9'), box('5', 2)], { limits: { maxRuntimeMs: 1 } }),
	).rejects.toThrow();
});
