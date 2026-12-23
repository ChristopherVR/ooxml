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
