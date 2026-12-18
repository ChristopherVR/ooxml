// Undo in a shared drawing takes back one person's own change and nothing else: whatever the
// order of the undos, each peer ends with exactly the drawing the edits still in force give.
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';
import { type VisioEdit, createVsdx, editVsdx } from '../index';
import { DrawingKeys } from './keys';
import { snapshotDrawing } from './snapshot';
import {
	type Change,
	type Link,
	type LinkedPeer,
	linkedPeers,
	shown,
} from './test-support/linked-peers';
import { addMaster, masterShape } from './test-support/masters';

type Room = Awaited<ReturnType<typeof linkedPeers>>;
const rooms: Room[] = [];
afterEach(() => {
	for (const room of rooms.splice(0)) room.destroy();
});

const on = { pageId: '0' } as const;
const rect = (id: string, x: number): VisioEdit => ({
	...on,
	type: 'create-rectangle',
	shapeId: id,
	x,
	y: 2,
	width: 1,
	height: 1,
});
const remove = (id: string): VisioEdit => ({ ...on, type: 'delete-shape', shapeId: id });
const move = (id: string, x: number): VisioEdit => ({
	...on,
	type: 'move-shape',
	shapeId: id,
	x,
	y: 3,
});
const write = (id: string, text: string): VisioEdit => ({
	...on,
	type: 'replace-plain-text',
	shapeId: id,
	text,
});
const order = (id: string, to: 'front' | 'back'): VisioEdit => ({
	...on,
	type: 'reorder-shape',
	shapeId: id,
	order: to,
});

/** Four boxes, 5 and 6 grouped as 7, a connector 8 from 1 to 2, and a second page. */
async function drawing(): Promise<Uint8Array> {
	let bytes = await createVsdx();
	const steps: VisioEdit[][] = [
		[rect('1', 1), rect('2', 3), rect('3', 5), rect('4', 7), rect('5', 1.5), rect('6', 3.5)],
		[{ type: 'insert-page', pageId: '9', afterPageId: '0', name: 'Second' }],
		[{ ...rect('1', 1), pageId: '9' } as VisioEdit],
		[{ ...on, type: 'group-shapes', shapeId: '7', memberIds: ['5', '6'] }],
		[
			{
				...on,
				type: 'create-line',
				shapeId: '8',
				beginX: 1,
				beginY: 2,
				endX: 3,
				endY: 2,
				connect: { begin: '1', end: '2' },
			},
		],
	];
	for (const step of steps) bytes = (await editVsdx(bytes, step)).bytes;
	return bytes;
}
let seeded: Promise<Uint8Array> | undefined;
const seed = () => (seeded ??= drawing());

/** The room after each of `edits` is made in turn by a person who sees the others' changes. */
async function drawn(count: number, edits: [number, Change][]): Promise<unknown> {
	const room = await linkedPeers(count, await seed());
	rooms.push(room);
	for (const [who, list] of edits) {
		await room.edit(room.peers[who]!, list);
		await room.settle();
	}
	return shown(room.peers[0]!);
}

/** Takes the shape `id` out of the page XML: for what the edit API refuses (groups, members). */
const cut =
	(id: string): Change =>
	async (zip) => {
		let path = '';
		let xml = '';
		for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/)) {
			const text = await file.async('string');
			if (text.includes('Type="Group"')) [path, xml] = [file.name, text];
		}
		const start = xml.search(new RegExp(`<Shape ID="${id}"`));
		let depth = 0;
		for (const tag of xml.slice(start).matchAll(/<(\/?)Shape[\s>]/g)) {
			depth += tag[1] ? -1 : 1;
			if (depth) continue;
			zip.file(path, xml.slice(0, start) + xml.slice(start + tag.index + '</Shape>'.length));
			return;
		}
		throw new Error(`No shape ${id}`);
	};

interface Case {
	name: string;
	/** What each person does, in the order that gives the expected drawing one after the other. */
	edits: Change[];
	/** The order the edits reach the room in, when it is another one. */
	sent?: number[];
}
/** `drawn` for the people in `live` of one case; every mode and order of undos compares with it. */
const expected = new Map<string, Promise<unknown>>();
function only({ name, edits }: Case, live: ReadonlySet<number>): Promise<unknown> {
	const who = [...live].sort();
	const key = `${name}:${who.join()}`;
	let result = expected.get(key);
	if (!result)
		expected.set(
			key,
			(result = drawn(
				edits.length,
				who.map((i) => [i, edits[i]!]),
			)),
		);
	return result;
}

const cases: Case[] = [
	{ name: 'deletes of two shapes', edits: [[remove('3')], [remove('4')]] },
	{
		name: 'deletes of three shapes by three people',
		edits: [[remove('2')], [remove('3')], [remove('4')]],
	},
	{ name: 'a delete and a move of another shape', edits: [[remove('3')], [move('4', 9)]] },
	{ name: 'a delete and a text edit of another shape', edits: [[remove('3')], [write('4', 'Hi')]] },
	{
		name: 'a delete, then a move of the same shape',
		edits: [[move('3', 9)], [remove('3')]],
		sent: [1, 0],
	},
	{
		name: 'a delete, then a text edit of the same shape',
		edits: [[write('3', 'Hi')], [remove('3')]],
		sent: [1, 0],
	},
	{ name: 'a move and a text edit of one shape', edits: [[move('3', 9)], [write('3', 'Hi')]] },
	{ name: 'a delete and an added shape', edits: [[remove('3')], [rect('20', 8)]] },
	{
		name: 'a page delete and a shape delete',
		edits: [[{ type: 'delete-page', pageId: '9' }], [remove('3')]],
	},
	{
		name: 'a page delete, then a move on that page',
		edits: [
			[{ ...move('1', 4), pageId: '9' } as VisioEdit],
			[{ type: 'delete-page', pageId: '9' }],
		],
		sent: [1, 0],
	},
	{ name: 'a connected shape delete and another delete', edits: [[remove('2')], [remove('3')]] },
	{ name: 'a connector delete and a delete', edits: [[remove('8')], [remove('3')]] },
	{ name: 'a group delete and another delete', edits: [cut('7'), [remove('3')]] },
	{ name: 'deletes of two members of a group', edits: [cut('5'), cut('6')] },
	{ name: 'a member delete and a delete outside the group', edits: [cut('5'), [remove('3')]] },
	{
		name: 'an ungroup and a delete',
		edits: [[{ ...on, type: 'ungroup-shape', shapeId: '7' }], [remove('3')]],
	},
	{
		name: 'a grouping and a delete',
		edits: [[{ ...on, type: 'group-shapes', shapeId: '30', memberIds: ['3', '4'] }], [remove('8')]],
	},
	{ name: 'a restack and a delete', edits: [[order('1', 'front')], [remove('4')]] },
	{ name: 'a restack to the back and a move', edits: [[order('4', 'back')], [move('3', 9)]] },
	{
		name: 'two page edits',
		edits: [
			[{ type: 'rename-page', pageId: '9', name: 'X' }],
			[{ type: 'set-page-size', pageId: '0', width: 5, height: 5 }],
		],
	},
];

describe.each(['offline', 'late'] as Link[])('undo after edits made %s', (mode) => {
	describe.each(cases)('$name', (test) => {
		const { edits, sent } = test;
		const people = edits.map((_, i) => i);
		const orders = [people, [...people].reverse()].map((who) => ({ who, name: who.join() }));
		it.each(orders)('undone in the order $name', async ({ who }) => {
			const room = await linkedPeers(edits.length, await seed());
			rooms.push(room);
			const { peers } = room;
			await room.apart(mode, async () => {
				for (const i of sent ?? people) await room.edit(peers[i]!, edits[i]!);
			});
			const live = new Set(people);
			const check = async (when: string) => {
				await room.settle();
				const want = await only(test, live);
				for (const peer of peers) expect(shown(peer), when).toEqual(want);
			};
			await check('after syncing');
			for (const i of who) {
				expect(await peers[i]!.binding.undo()).toBe(true);
				live.delete(i);
				await check(`undo by ${i}`);
				expect(await peers[i]!.binding.redo()).toBe(true);
				live.add(i);
				await check(`redo by ${i}`);
				expect(await peers[i]!.binding.undo()).toBe(true);
				live.delete(i);
				await check(`second undo by ${i}`);
			}
			for (const i of who) {
				expect(await peers[i]!.binding.redo()).toBe(true);
				live.add(i);
				await check(`final redo by ${i}`);
			}
			for (const peer of peers) expect(peer.errors).toEqual([]);
		});
	});
});

async function live(people = 2): Promise<Room> {
	const room = await linkedPeers(people, await seed());
	rooms.push(room);
	return room;
}
const pageXml = async (peer: LinkedPeer): Promise<string> => {
	const zip = await JSZip.loadAsync(peer.side.bytes);
	const pages = await Promise.all(
		zip.file(/^visio\/pages\/page\d+\.xml$/).map((file) => file.async('string')),
	);
	return pages.find((xml) => xml.includes('Type="Group"'))!;
};

describe('undo beside a collaborator', () => {
	it.each(['offline', 'late'] as Link[])('keeps two restacks made %s', async (mode) => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.apart(mode, async () => {
			await room.edit(a, [order('1', 'front')]);
			await room.edit(b, [order('4', 'back')]);
		});
		const ids = async (peer: LinkedPeer) =>
			(await peer.side.model()).pages[0]!.shapes.map((s) => s.id);
		for (const peer of [a, b]) expect((await ids(peer))[0]).toBe('4');
		for (const peer of [a, b]) expect((await ids(peer)).at(-1)).toBe('1');
		await b.binding.undo();
		await room.settle();
		for (const peer of [a, b]) expect((await ids(peer)).at(-1)).toBe('1');
	});

	it.each(['live', 'offline', 'late'] as Link[])(
		'never leaves a moved shape without its position after a %s delete of it',
		async (mode) => {
			const room = await live();
			const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
			await room.apart(mode, async () => {
				await room.edit(a, [move('3', 9)]);
				if (mode === 'live') await room.settle();
				await room.edit(b, [remove('3')]);
			});
			await b.binding.undo();
			await room.settle();
			for (const peer of [a, b, a, b, a]) {
				for (const step of ['undo', 'redo', 'undo', 'redo'] as const) {
					await peer.binding[step]();
					await room.settle();
					for (const at of [a, b]) {
						const shape = /<Shape ID="3"[\s\S]*?<\/Shape>/.exec(await pageXml(at))?.[0];
						if (shape) expect(shape).toMatch(/N="PinX" V="(5|5\.5|9)"/);
					}
				}
			}
			expect([...a.errors, ...b.errors]).toEqual([]);
		},
	);

	it.each(['offline', 'late'] as Link[])('both delete one shape (%s)', async (mode) => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		const before = shown(a);
		await room.apart(mode, async () => {
			await room.edit(a, [remove('3')]);
			// Nothing left to write when the room already lacks it.
			await b.side.edit(remove('3'));
		});
		await a.binding.undo();
		await room.settle();
		await b.binding.undo();
		await room.settle();
		for (const peer of [a, b]) expect(shown(peer)).toEqual(before);
	});
});

describe('undo of something a collaborator uses', () => {
	const usesMaster =
		(shapeId: string): Change =>
		async (zip) => {
			const [list] = zip.file('visio/masters/masters.xml')
				? [await text(zip, 'visio/masters/masters.xml')]
				: [''];
			const id = /<Master ID="(\d+)"/.exec(list)![1];
			const path = (await groupPage(zip))!;
			zip.file(
				path,
				(await text(zip, path)).replace(
					/<\/Shapes>(?![\s\S]*<\/Shapes>)/,
					`<Shape ID="${shapeId}" Type="Shape" Master="${id}"><Cell N="PinX" V="2"/></Shape></Shapes>`,
				),
			);
		};
	const text = (zip: JSZip, path: string) => zip.file(path)!.async('string');
	const groupPage = async (zip: JSZip) => {
		for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/))
			if ((await file.async('string')).includes('Type="Group"')) return file.name;
		return undefined;
	};
	const master =
		(id: string, media?: { path: string; bytes: number[]; ext: string; type: string }): Change =>
		(zip) =>
			addMaster(zip, {
				id,
				unique: `{${id}}`,
				shapes: masterShape('1', 1),
				...(media ? { media } : {}),
			});
	/** The masters a reader finds through the package's relationships, with their shapes. */
	const masters = async (peer: LinkedPeer) =>
		(await snapshotDrawing(peer.side.bytes, new DrawingKeys('reader'))).masters.map((m) => [
			m.id,
			m.shapes.length,
			m.rels !== undefined,
		]);
	const png = { path: 'm.png', bytes: [1, 2, 3], ext: 'png', type: 'image/png' };

	it('keeps a master, its picture and its shapes while their shape stands', async () => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, master('2', png));
		await room.settle();
		await room.edit(b, usesMaster('40'));
		await room.settle();
		await a.binding.undo();
		await room.settle();
		for (const peer of [a, b]) {
			expect(await masters(peer)).toEqual([['2', 1, true]]);
			expect(await peer.side.binary('visio/media/m.png')).toEqual(new Uint8Array([1, 2, 3]));
		}
	});

	it('removes a master nobody else uses, and brings it back on redo', async () => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, master('2'));
		await room.settle();
		await a.binding.undo();
		await room.settle();
		for (const peer of [a, b]) {
			expect(await masters(peer)).toEqual([]);
			expect(await peer.side.text('visio/masters/masters.xml')).toBeUndefined();
		}
		await a.binding.redo();
		await room.settle();
		for (const peer of [a, b]) expect(await masters(peer)).toEqual([['2', 1, false]]);
	});

	it('keeps their master when the first one of the drawing is undone', async () => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, master('2'));
		await room.settle();
		await room.edit(b, master('3'));
		await room.settle();
		await a.binding.undo();
		await room.settle();
		for (const peer of [a, b]) expect(await masters(peer)).toEqual([['3', 1, false]]);
	});

	it('keeps the bytes of a picture they also inserted', async () => {
		const room = await live();
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, master('2', png));
		await room.settle();
		await room.edit(b, master('3', { ...png, path: 'other.png' }));
		await room.settle();
		await a.binding.undo();
		await room.settle();
		for (const peer of [a, b])
			expect(await peer.side.binary('visio/media/other.png')).toEqual(new Uint8Array([1, 2, 3]));
	});
});
