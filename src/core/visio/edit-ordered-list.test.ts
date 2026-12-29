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
	// The list has closed up around the two items left.
	expect(await move(6.55)).toMatchObject({ memberIds: ['3', '2', '1'] });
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
		expect((await read(imported)).shapes[0]!.structure).toMatchObject({ editable: true });
		// Members that break the rule already stay and can be reordered or taken out.
		const kept = await editVsdx(imported, [
			{ type: 'set-container-members', shapeId: '4', pageId, memberIds: ['1'] },
		]);
		expect((await read(kept.bytes)).shapes[0]!.structure).toMatchObject({ memberIds: ['1'] });
		// A shape without categories meets an exclusion but not a requirement.
		const added = editVsdx(imported, [
			{ type: 'create-rectangle', pageId, shapeId: '6', x: 9, y: 1, width: 1, height: 1 },
			{ type: 'set-container-members', shapeId: '4', pageId, memberIds: [...ids, '6'] },
		]);
		if (rule === 'msvSDListRequiredCategories')
			await expect(added).rejects.toMatchObject({ code: 'CONTAINER_CATEGORY' });
		else await expect(added).resolves.toBeDefined();
		const saved = await editVsdx(imported, [
			{ type: 'create-rectangle', pageId, shapeId: '5', x: 1, y: 1, width: 1, height: 1 },
		]);
		expect(saved.changedParts).toContain(path);
		const page = await read(saved.bytes);
		expect(page.shapes.find((shape) => shape.id === '5')).toBeDefined();
		expect(page.shapes.find((shape) => shape.id === '4')?.structure).toMatchObject({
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

it('lets a dropped shape join only when its categories meet the rules of the list', async () => {
	const path = 'visio/pages/page1.xml';
	const withRow = async (bytes: Uint8Array, id: string, name: string, value: string) => {
		const root = await (await VisioPackage.open(bytes)).readXml(path);
		const sheet = topShape(root, id)!;
		const make = (tag: string, attributes: Record<string, string>) => {
			const node = root.ownerDocument!.createElementNS(root.namespaceURI, tag);
			for (const [key, text] of Object.entries(attributes)) node.setAttribute(key, text);
			return node;
		};
		let user = children(sheet, 'Section').find((node) => attribute(node, 'N') === 'User');
		if (!user) sheet.appendChild((user = make('Section', { N: 'User' })));
		const row = make('Row', { N: name });
		row.appendChild(make('Cell', { N: 'Value', V: value, U: 'STR', F: `"${value}"` }));
		user.appendChild(row);
		const zip = await JSZip.loadAsync(bytes);
		zip.file(path, buildXml(root.ownerDocument!));
		return zip.generateAsync({ type: 'uint8array' });
	};
	const ruled = await withRow(
		await list('vertical-list'),
		'4',
		'msvSDListRequiredCategories',
		'Pumps;Valves',
	);
	const other = (
		await editVsdx(ruled, [
			{ type: 'create-rectangle', pageId, shapeId: '6', x: 9, y: 1, width: 0.5, height: 0.5 },
		])
	).bytes;
	const members = async (bytes: Uint8Array) =>
		(await read(await drag(bytes, '6', 2, 7.4))).shapes.find((shape) => shape.id === '4')!
			.structure;
	expect(await members(other)).toMatchObject({ memberIds: ['3', '2', '1'] });
	const pump = await withRow(other, '6', 'msvShapeCategories', 'Pumps');
	expect(await members(pump)).toMatchObject({ memberIds: expect.arrayContaining(['6']) });
});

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

const num = (bytes: Uint8Array, id: string, cell: string) =>
	VisioPackage.open(bytes).then(async (pkg) =>
		Number(
			attribute(cells(topShape(await pkg.readXml('visio/pages/page1.xml'), id)!).get(cell), 'V'),
		),
	);
async function sizedList(style: 'vertical-list' | 'horizontal-list', scale?: number) {
	let bytes = await createVsdx();
	if (scale)
		bytes = (
			await editVsdx(bytes, [
				{ type: 'set-page-setup', pageId, scale: { page: 1, drawing: scale, unit: 'FT' } },
			])
		).bytes;
	const k = scale ?? 1;
	const sizes = [
		[1, 1],
		[2, 0.5],
		[1.5, 1.25],
	] as const;
	bytes = (
		await editVsdx(
			bytes,
			ids.map((shapeId, i) => ({
				type: 'create-rectangle' as const,
				shapeId,
				pageId,
				x: (2 + i * 1.5) * k,
				y: (6 + i) * k,
				width: sizes[i]![0] * k,
				height: sizes[i]![1] * k,
			})),
		)
	).bytes;
	const page = await read(bytes);
	const command = visioContainerCommand(page, ids, style, 'List')!;
	return (await editVsdx(bytes, visioContainerInsertionEdits(page, command))).bytes;
}
const left = async (bytes: Uint8Array, id: string) =>
	(await num(bytes, id, 'PinX')) - (await num(bytes, id, 'Width')) / 2;
const top = async (bytes: Uint8Array, id: string) =>
	(await num(bytes, id, 'PinY')) + (await num(bytes, id, 'Height')) / 2;

it.each([
	['vertical-list', left],
	['horizontal-list', top],
] as const)(
	'writes alignment 0 for a %s and keeps the other items across the axis after a drag',
	async (style, edge) => {
		const bytes = await sizedList(style);
		const page = await read(bytes);
		expect(page.shapes[0]!.structure).toMatchObject({ type: 'list' });
		const before = await Promise.all(ids.map((id) => edge(bytes, id)));
		// All items share one edge: alignment 0 is left (vertical) or top (horizontal).
		for (const value of before) expect(value).toBeCloseTo(before[0]!);
		const out = await drag(
			bytes,
			'2',
			style === 'vertical-list' ? 2.1 : 3.3,
			style === 'vertical-list' ? 7.9 : 8.2,
		);
		const after = await Promise.all(ids.map((id) => edge(out, id)));
		after.forEach((value, index) => expect(value).toBeCloseTo(before[index]!));
	},
);

it('keeps list margin and spacing constant on paper on a scaled page', async () => {
	const bytes = await sizedList('vertical-list', 12);
	const list = (await read(bytes)).shapes[0]!.id;
	const pkg = await VisioPackage.open(bytes);
	const sheet = topShape(await pkg.readXml('visio/pages/page1.xml'), list)!;
	const row = (name: string) =>
		Number(
			attribute(
				children(
					Array.from(sheet.getElementsByTagNameNS(sheet.namespaceURI, 'Row')).find(
						(node) => attribute(node, 'N') === name,
					),
					'Cell',
				)[0],
				'V',
			),
		);
	// A quarter inch on paper is three drawing feet at 1 in = 12 ft.
	expect(row('msvSDListSpacing')).toBeCloseTo(3);
	expect(row('msvSDContainerMargin')).toBeCloseTo(3);
	const out = await drag(bytes, '1', 2 * 12, 6.5 * 12);
	const ordered = (await read(out)).shapes[0]!.structure as { memberIds: string[] };
	const heights: Record<string, number> = { '1': 12, '2': 6, '3': 15 };
	const tops = await Promise.all(
		ordered.memberIds.map(async (id) => [id, await top(out, id)] as const),
	);
	for (let i = 1; i < tops.length; i++)
		expect(tops[i - 1]![1] - heights[tops[i - 1]![0]]! - tops[i]![1]).toBeCloseTo(3);
});

it('keeps a connector glued to the connection points of items that the reflow moves', async () => {
	const start = await sizedList('vertical-list');
	const wired = (
		await editVsdx(start, [
			{
				type: 'create-line',
				pageId,
				shapeId: '9',
				beginX: 0,
				beginY: 0,
				endX: 5,
				endY: 5,
				connect: { begin: '1', end: '3' },
			} as never,
		])
	).bytes;
	const connects = async (bytes: Uint8Array) =>
		children(
			(
				await (await VisioPackage.open(bytes)).readXml('visio/pages/page1.xml')
			).getElementsByTagNameNS('*', 'Connects')[0],
			'Connect',
		).map((node) => Array.from(node.attributes, (a) => `${a.name}=${a.value}`).join(' '));
	const records = await connects(wired);
	expect(records).toHaveLength(2);
	const out = await drag(wired, '1', 2.2, 9.1);
	// The list reflowed: the dragged item moved to its slot.
	expect(await pins(out)).not.toEqual(await pins(wired));
	expect(await connects(out)).toEqual(records);
	// Whole-shape glue ends on the middle of a side of the shape it is glued to.
	const sides = async (id: string) => {
		const x = await num(out, id, 'PinX'),
			y = await num(out, id, 'PinY');
		const w = (await num(out, id, 'Width')) / 2,
			h = (await num(out, id, 'Height')) / 2;
		return [
			[x - w, y],
			[x + w, y],
			[x, y - h],
			[x, y + h],
		];
	};
	for (const [id, cx, cy] of [
		['1', 'BeginX', 'BeginY'],
		['3', 'EndX', 'EndY'],
	] as const) {
		const point = [await num(out, '9', cx), await num(out, '9', cy)];
		const near = (await sides(id)).some(
			([x, y]) => Math.abs(x! - point[0]!) < 1e-6 && Math.abs(y! - point[1]!) < 1e-6,
		);
		expect(near, `connector end at ${point} is not a side midpoint of shape ${id}`).toBe(true);
	}
});
