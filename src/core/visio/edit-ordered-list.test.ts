import JSZip from 'jszip';
import { buildXml } from '../xml/index';
import { expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { VisioPackage } from './package';
import { attribute, children } from './sheet';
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

it.each([
	['msvSDListRequiredCategories', 'Pumps;Valves'],
	['msvSDListExcludedCategories', 'Spare;Retired'],
])(
	'preserves an imported %s rule and existing membership across a same-page edit',
	async (rule, value) => {
		const path = 'visio/pages/page1.xml';
		const original = await list('horizontal-list');
		const root = await (await VisioPackage.open(original)).readXml(path);
		const listShape = topShape(root, '4')!;
		const user = children(listShape, 'Section').find(
			(section) => attribute(section, 'N') === 'User',
		)!;
		const row = root.ownerDocument!.createElementNS(root.namespaceURI, 'Row');
		row.setAttribute('N', rule);
		const cell = root.ownerDocument!.createElementNS(root.namespaceURI, 'Cell');
		cell.setAttribute('N', 'Value');
		cell.setAttribute('U', 'STR');
		cell.setAttribute('V', value);
		cell.setAttribute('F', `"${value}"`);
		row.appendChild(cell);
		user.appendChild(row);
		const zip = await JSZip.loadAsync(original);
		zip.file(path, buildXml(root.ownerDocument!));
		const imported = await zip.generateAsync({ type: 'uint8array' });
		await expect(
			editVsdx(imported, [
				{ type: 'set-container-members', shapeId: '4', pageId, memberIds: ['1'] },
			]),
		).rejects.toMatchObject({ code: 'EDIT_TARGET_NOT_FOUND' });
		const saved = await editVsdx(imported, [
			{ type: 'create-rectangle', pageId, shapeId: '5', x: 1, y: 1, width: 1, height: 1 },
		]);
		expect(saved.changedParts).toContain(path);
		const page = await read(saved.bytes);
		expect(page.shapes.find((shape) => shape.id === '5')).toBeDefined();
		expect(page.shapes.find((shape) => shape.id === '4')?.structure).toEqual({
			type: 'list',
			direction: 0,
			memberIds: ids,
		});
		const reopened = await (await VisioPackage.open(saved.bytes)).readXml(path);
		const sheet = topShape(reopened, '4')!;
		const savedRule = Array.from(sheet.getElementsByTagNameNS(sheet.namespaceURI, 'Row')).find(
			(node) => attribute(node, 'N') === rule,
		);
		const savedValue = children(savedRule, 'Cell')[0];
		expect(attribute(savedValue, 'F')).toBe(`"${value}"`);
		expect(attribute(savedValue, 'V')).toBe(value);
		expect(attribute(savedValue, 'U')).toBe('STR');
		for (const id of ['4', ...ids])
			expect(await relation(saved.bytes, id)).toBe(await relation(imported, id));
	},
);

const pins = async (bytes: Uint8Array) =>
	Object.fromEntries(
		(await read(bytes)).shapes.map((s) => [s.id, [s.rotation!.pinX, s.rotation!.pinY]]),
	);
async function drag(bytes: Uint8Array, shapeId: string, x: number, y: number) {
	const page = await read(bytes);
	const command: VisioEdit = { type: 'move-shape', pageId, shapeId, x, y };
	return (await editVsdx(bytes, [command, visioContainerUpkeep(page, [command])!])).bytes;
}
async function setRow(bytes: Uint8Array, listId: string, name: string, value: string) {
	const path = 'visio/pages/page1.xml';
	const root = await (await VisioPackage.open(bytes)).readXml(path);
	const row = Array.from(
		topShape(root, listId)!.getElementsByTagNameNS(root.namespaceURI, 'Row'),
	).filter((node) => attribute(node, 'N') === name)[0]!;
	const cell = children(row, 'Cell')[0]!;
	cell.setAttribute('V', value);
	cell.setAttribute('F', value);
	const zip = await JSZip.loadAsync(bytes);
	zip.file(path, buildXml(root.ownerDocument!));
	return zip.generateAsync({ type: 'uint8array' });
}

it('snaps a dragged item into its slot and closes the gap when one leaves', async () => {
	const start = await list('vertical-list');
	expect(await pins(start)).toMatchObject({ '1': [2, 5.5], '2': [2, 6.75], '3': [2, 8] });
	// Item 1 (bottom) dropped between 3 and 2: reading order top to bottom is 3, 1, 2.
	const dropped = await drag(start, '1', 2.2, 7.4);
	expect((await read(dropped)).shapes[0]!.structure).toMatchObject({ memberIds: ['3', '1', '2'] });
	const slots = await pins(dropped);
	expect(slots['3']![1]! - slots['1']![1]!).toBeCloseTo(1.25);
	expect(slots['1']![1]! - slots['2']![1]!).toBeCloseTo(1.25);
	expect([slots['1']![0], slots['2']![0], slots['3']![0]]).toEqual([2, 2, 2]);
	// Taking an item out closes the gap it left.
	const out = await drag(start, '2', 9, 2);
	expect((await read(out)).shapes[0]!.structure).toMatchObject({ memberIds: ['3', '1'] });
	const left = await pins(out);
	expect(left['3']![1]! - left['1']![1]!).toBeCloseTo(1.25);
	expect(await relation(out, '2')).toBeUndefined();
	// Survives save and reopen: another unrelated edit keeps the positions.
	const saved = await editVsdx(dropped, [
		{ type: 'create-rectangle', pageId, shapeId: '9', x: 9, y: 1, width: 1, height: 1 },
	]);
	expect(await pins(saved.bytes)).toMatchObject(slots);
});

it('reflows to the direction, spacing and alignment cells', async () => {
	let bytes = await list('horizontal-list');
	bytes = await setRow(bytes, '4', 'msvSDListSpacing', '0.5');
	bytes = await setRow(bytes, '4', 'msvSDListDirection', '1');
	const out = await drag(bytes, '2', 3.4, 8);
	const slots = await pins(out);
	// Right to left, 1 inch wide items, 0.5 gap: pitch 1.5 and the first item at the right margin.
	const xs = ['1', '2', '3'].map((id) => slots[id]![0]!);
	expect(xs[1]! - xs[0]!).toBeCloseTo(1.5);
	expect(xs[2]! - xs[1]!).toBeCloseTo(1.5);
});

it('keeps the new order but moves nothing when a member is locked in place', async () => {
	const path = 'visio/pages/page1.xml';
	const start = await list('vertical-list');
	const root = await (await VisioPackage.open(start)).readXml(path);
	const lock = root.ownerDocument!.createElementNS(root.namespaceURI, 'Cell');
	lock.setAttribute('N', 'LockMoveY');
	lock.setAttribute('V', '1');
	topShape(root, '2')!.appendChild(lock);
	const zip = await JSZip.loadAsync(start);
	zip.file(path, buildXml(root.ownerDocument!));
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	const out = await drag(bytes, '1', 2, 7.4);
	expect((await read(out)).shapes[0]!.structure).toMatchObject({ memberIds: ['3', '1', '2'] });
	const slots = await pins(out);
	expect(slots['2']).toEqual([2, 6.75]);
	expect(slots['1']).toEqual([2, 7.4]);
});

it('keeps a connector glued to an item that the reflow moves', async () => {
	const start = await list('vertical-list');
	const wired = await editVsdx(start, [
		{
			type: 'create-line',
			pageId,
			shapeId: '9',
			beginX: 2,
			beginY: 5.5,
			endX: 9,
			endY: 5.5,
			connect: { begin: '1', end: '3' },
		} as never,
	]);
	const before = (await read(wired.bytes)).connectors.find((c) => c.fromShapeId === '9')!;
	const out = await drag(wired.bytes, '1', 2.2, 7.4);
	const page = await read(out);
	const after = page.connectors.find((c) => c.fromShapeId === '9' || c.toShapeId === '9');
	expect(before).toBeDefined();
	expect(after).toBeDefined();
	expect(page.shapes.find((s) => s.id === '9')?.rotation?.pinY).not.toBe(5.5);
});
