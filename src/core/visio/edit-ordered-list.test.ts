import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { VisioPackage } from './package';
import { attribute } from './sheet';
import { topShape } from './edit-connector';
import { cells } from './edit-geometry-cells';
import {
	visioContainerCommand,
	visioContainerInsertionEdits,
	visioContainerUpkeep,
} from './ui/diagram-parts';
import { visioMoveTargets } from './ui/shape-move';

const pageId = '0';
const ids = ['1', '2', '3'];
const read = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;
async function list(style: 'vertical-list' | 'horizontal-list') {
	const shapes = await editVsdx(
		await createVsdx(),
		ids.map((shapeId, i) => ({
			type: 'create-rectangle' as const,
			shapeId,
			pageId,
			x: 2 + i * 1.5,
			y: 6 + i,
			width: 1,
			height: 1,
		})),
	);
	const page = await read(shapes.bytes);
	const command = visioContainerCommand(page, ['2', '3', '1'], style, 'List')!;
	return (await editVsdx(shapes.bytes, visioContainerInsertionEdits(page, command))).bytes;
}
async function relation(bytes: Uint8Array, id: string) {
	const root = await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml');
	return attribute(cells(topShape(root, id)!).get('Relationships'), 'F');
}

// Both files reopened in Visio 16. ContainerProperties.GetListMembers returned 1,2,3 and
// 3,2,1. MemberOfContainers gave 4 for each item. The list spacing was 0.25 in each file.
it.each(['horizontal-list', 'vertical-list'] as const)(
	'writes %s with ordered forward and reverse relations',
	async (style) => {
		const bytes = await list(style);
		const page = await read(bytes);
		const vertical = style === 'vertical-list';
		const order = vertical ? ['3', '2', '1'] : ids;
		expect(page.shapes[0]!.structure).toMatchObject({
			type: 'list',
			memberIds: order,
			direction: vertical ? 2 : 0,
			editable: true,
		});
		expect(page.shapes.slice(1).map((s) => [s.rotation!.pinX, s.rotation!.pinY])).toEqual(
			vertical
				? [
						[2, 5.5],
						[2, 6.75],
						[2, 8],
					]
				: [
						[2, 8],
						[3.25, 8],
						[4.5, 8],
					],
		);
		expect(visioMoveTargets(page, ['4'])).toEqual(['4', ...order]);
		expect(await relation(bytes, '4')).toBe(
			'SUM(DEPENDSON(2,' + order.map((id) => 'Sheet.' + id + '!SheetRef()').join(',') + '))',
		);
		for (const id of ids)
			expect(await relation(bytes, id)).toBe('SUM(DEPENDSON(5,Sheet.4!SheetRef()))');
	},
);

it('reorders on drag, detaches on exit, rejoins on drop and honours membership locks', async () => {
	let bytes: Uint8Array = await list('vertical-list');
	const move = async (y: number) => {
		const page = await read(bytes);
		const command: VisioEdit = { type: 'move-shape', pageId, shapeId: '1', x: 2, y };
		bytes = (await editVsdx(bytes, [command, visioContainerUpkeep(page, [command])!])).bytes;
		return (await read(bytes)).shapes[0]!.structure;
	};
	expect(await move(7.5)).toMatchObject({ memberIds: ['3', '1', '2'] });
	expect(await move(2)).toMatchObject({ memberIds: ['3', '2'] });
	expect(await relation(bytes, '1')).toBeUndefined();
	expect(await move(5.5)).toMatchObject({ memberIds: ['3', '2', '1'] });
	const locked = await editVsdx(bytes, [
		{ type: 'set-container-options', shapeId: '4', pageId, locked: true },
	]);
	await expect(
		editVsdx(locked.bytes, [
			{ type: 'set-container-members', shapeId: '4', pageId, memberIds: ids },
		]),
	).rejects.toMatchObject({ code: 'CONTAINER_LOCKED' });
	await expect(
		editVsdx(bytes, [
			{
				type: 'insert-container',
				shapeId: '5',
				pageId,
				memberIds: ids,
				style: 'vertical-list',
				heading: 'Second',
			},
		]),
	).rejects.toMatchObject({ code: 'UNSUPPORTED_GEOMETRY_EDIT' });
	const empty = await editVsdx(bytes, [
		{ type: 'set-container-members', shapeId: '4', pageId, memberIds: [] },
	]);
	expect(await relation(empty.bytes, '4')).toBe('SUM(DEPENDSON(2))');
	for (const id of ids) expect(await relation(empty.bytes, id)).toBeUndefined();
});
