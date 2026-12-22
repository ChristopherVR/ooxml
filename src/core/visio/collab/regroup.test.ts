// A position says where a shape is within the group it was written in. When one person groups or
// ungroups shapes while another moves them, the parent and the position can come from different
// people: the shape must still be where one of them left it, and its connector must hold it.
import { afterEach, describe, expect, it } from 'vitest';
import { type VisioEdit, createVsdx, editVsdx, parseVsdx } from '../index';
import type { VisioShape } from '../model';
import { type Change, type LinkedPeer, linkedPeers, shown } from './test-support/linked-peers';
import { refusals, staleLines, unsettled } from './test-support/workable';

type Room = Awaited<ReturnType<typeof linkedPeers>>;
const rooms: Room[] = [];
afterEach(() => {
	for (const room of rooms.splice(0)) room.destroy();
});

const on = { pageId: '0' } as const;
const box = (shapeId: string, x: number, y: number): VisioEdit => ({
	...on,
	type: 'create-rectangle',
	shapeId,
	x,
	y,
	width: 1,
	height: 1,
});
const line: VisioEdit = {
	...on,
	type: 'create-line',
	shapeId: '3',
	beginX: 4,
	beginY: 4,
	endX: 7,
	endY: 6,
	connect: { begin: '1', end: '2' },
};
const groupAs = (shapeId: string, ...memberIds: string[]): VisioEdit => ({
	...on,
	type: 'group-shapes',
	shapeId,
	memberIds,
});
const group = (...memberIds: string[]): VisioEdit => groupAs('9', ...memberIds);
const ungroupOf = (shapeId: string): VisioEdit => ({ ...on, type: 'ungroup-shape', shapeId });
const ungroup = ungroupOf('9');
const turn: VisioEdit = { ...on, type: 'rotate-shape', shapeId: '9', angle: Math.PI / 6 };
const move = (shapeId: string, x: number, y: number): VisioEdit => ({
	...on,
	type: 'move-shape',
	shapeId,
	x,
	y,
});

/** Places a member of a group: what the edit commands leave to the group. */
const inside =
	(shapeId: string, cells: Record<string, number>): Change =>
	async (zip) => {
		const [file] = zip.file(/^visio\/pages\/page\d+\.xml$/);
		let xml = await file!.async('string');
		for (const [name, value] of Object.entries(cells)) {
			const cell = new RegExp(
				`(<Shape ID=["']${shapeId}["'][^]*?<Cell N=["']${name}["'][^>]*? V=["'])[^"']*`,
			);
			expect(xml).toMatch(cell);
			xml = xml.replace(cell, `$1${value}`);
		}
		zip.file(file!.name, xml);
	};

const start = (...steps: VisioEdit[][]): Promise<Room> => startWith(2, ...steps);
async function startWith(people: number, ...steps: VisioEdit[][]): Promise<Room> {
	let bytes = await createVsdx();
	for (const step of steps) bytes = (await editVsdx(bytes, step)).bytes;
	const room = await linkedPeers(people, bytes);
	rooms.push(room);
	return room;
}

const round = (value: number) => Math.round(value * 1e6) / 1e6 + 0;
/** What is on the page, whatever group it is in: centres of boxes, and ends of connectors. */
async function placed(peer: LinkedPeer) {
	const page = (await parseVsdx(peer.side.bytes)).pages[0]!;
	const out: Record<string, { x: number; y: number; angle?: number }> = {};
	const parents: Record<string, string> = {};
	const visit = (
		item: VisioShape,
		parent: string,
		toPage: (x: number, y: number) => { x: number; y: number },
	): void => {
		const [a, b, c, d, e, f] = item.transform;
		const own = (x: number, y: number) => toPage(a * x + c * y + e, b * x + d * y + f);
		parents[item.id] = parent;
		const mark = (name: string, x: number, y: number) => {
			const at = own(x, y);
			out[name] = { x: round(at.x), y: round(at.y) };
		};
		if (item.lineEnds) {
			mark(`${item.id}.begin`, item.lineEnds.begin.x, item.lineEnds.begin.y);
			mark(`${item.id}.end`, item.lineEnds.end.x, item.lineEnds.end.y);
		} else mark(item.id, item.width / 2, item.height / 2);
		for (const child of item.children) visit(child, item.id, own);
	};
	for (const item of page.shapes) visit(item, '', (x, y) => ({ x, y }));
	return { at: out, parents };
}
const views = async (room: Room) => {
	for (const peer of room.peers) {
		expect(peer.errors).toEqual([]);
		expect(shown(peer)).toEqual(shown(room.peers[0]!));
	}
	const all = await Promise.all(room.peers.map(placed));
	for (const view of all) expect(view).toEqual(all[0]);
	return all[0]!;
};

describe('undoing a change of group after someone moved a member', () => {
	it('keeps the place on the page of a shape that goes back into its group', async () => {
		const room = await start([box('1', 4, 4), box('2', 7, 6)], [group('1', '2')]);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, [ungroup]);
		await room.settle();
		await room.edit(b, [move('1', 8, 8)]);
		await room.settle();
		expect(await room.replay(a, 'undo')).toBe(true);
		await room.settle();
		const { at, parents } = await views(room);
		expect(parents['1']).toBe('9');
		expect(at['1']).toEqual({ x: 8, y: 8 });
		expect(at['2']).toEqual({ x: 7, y: 6 });
		expect(await room.replay(a, 'redo')).toBe(true);
		await room.settle();
		const again = await views(room);
		expect(again.parents['1']).toBe('');
		expect(again.at['1']).toEqual({ x: 8, y: 8 });
	});

	it('keeps the place on the page of a shape that leaves its group', async () => {
		const room = await start([box('1', 4, 4), box('2', 7, 6)]);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, [group('1', '2')]);
		await room.settle();
		// Inside the group, whose origin is (3.5, 3.5): on the page (4.5, 5.5).
		await room.edit(b, inside('1', { PinX: 1, PinY: 2 }));
		await room.settle();
		expect((await views(room)).at['1']).toEqual({ x: 4.5, y: 5.5 });
		expect(await room.replay(a, 'undo')).toBe(true);
		await room.settle();
		const { at, parents } = await views(room);
		expect(parents['1']).toBe('');
		expect(at['1']).toEqual({ x: 4.5, y: 5.5 });
		expect(at['2']).toEqual({ x: 7, y: 6 });
		expect(at['9']).toBeUndefined();
	});
});

describe.each(['offline', 'late'] as const)('at the same time, %s', (mode) => {
	// Which of two concurrent values wins depends on the client, so both people do both.
	it.each([
		[0, 1],
		[1, 0],
	])('person %i groups while person %i moves', async (grouping, moving) => {
		const room = await start([box('1', 4, 4), box('2', 7, 6)], [line]);
		const before = (await views(room)).at;
		await room.apart(mode, async () => {
			await room.edit(room.peers[grouping]!, [group('1', '2', '3')]);
			await room.edit(room.peers[moving]!, [move('1', 2, 9)]);
		});
		const { at, parents } = await views(room);
		expect([parents['1'], parents['2'], parents['3']]).toEqual(['9', '9', '9']);
		// The move or the place it had: never something in between.
		const moved = JSON.stringify(at['1']) === JSON.stringify({ x: 2, y: 9 });
		if (!moved) expect(at['1']).toEqual(before['1']);
		expect(at['2']).toEqual(before['2']);
		const alone = await start([box('1', 4, 4), box('2', 7, 6)], [line]);
		if (moved) await alone.edit(alone.peers[0]!, [move('1', 2, 9)]);
		await alone.settle();
		const want = (await views(alone)).at;
		expect(at['3.begin']).toEqual(want['3.begin']);
		expect(at['3.end']).toEqual(want['3.end']);
	});

	it.each([
		[0, 1],
		[1, 0],
	])('person %i ungroups a turned group while person %i moves a member', async (first, second) => {
		const room = await start(
			[box('1', 4, 4), box('2', 7, 6)],
			[group('1', '2')],
			[{ ...on, type: 'rotate-shape', shapeId: '9', angle: Math.PI / 6 }],
		);
		const before = (await views(room)).at;
		let moved: unknown;
		await room.apart(mode, async () => {
			await room.edit(room.peers[first]!, [ungroup]);
			await room.edit(room.peers[second]!, inside('1', { PinX: 1, PinY: 2, Angle: 0.25 }));
			moved = (await placed(room.peers[second]!)).at['1'];
		});
		const { at, parents } = await views(room);
		expect(parents['1']).toBe('');
		expect([moved, before['1']]).toContainEqual(at['1']);
		expect(at['2']).toEqual(before['2']);
		const page = (await parseVsdx(room.peers[0]!.side.bytes)).pages[0]!;
		const angle = page.shapes.find((item) => item.id === '1')!.rotation!.angle;
		const kept = JSON.stringify(at['1']) === JSON.stringify(before['1']);
		expect(angle).toBeCloseTo(Math.PI / 6 + (kept ? 0 : 0.25));
	});
});

/** Every way to give the roles to the people of a room of `count`. */
const orders = (count: number): number[][] =>
	count === 1
		? [[0]]
		: orders(count - 1).flatMap((order) =>
				Array.from({ length: count }, (_, at) => [
					...order.slice(0, at),
					count - 1,
					...order.slice(at),
				]),
			);

describe('shapes stay on the page', () => {
	it.each(orders(3))(
		'when an ungrouping inside an ungrouped group is undone (%i %i %i)',
		async (...who) => {
			const room = await startWith(
				3,
				[box('2', 2, 2), box('4', 4, 4), box('5', 7, 6)],
				[groupAs('7', '2', '4')],
			);
			const [a, b, c] = who.map((i) => room.peers[i]!) as [LinkedPeer, LinkedPeer, LinkedPeer];
			const before = (await views(room)).at;
			await room.apart('offline', async () => {
				await room.edit(a, [groupAs('8', '7', '5')]);
				await room.edit(c, [ungroupOf('7')]);
			});
			if ((await views(room)).parents['8'] !== undefined) {
				await room.edit(b, [ungroupOf('8')]);
				await room.settle();
			}
			await room.replay(c, 'undo');
			await room.settle();
			const { at } = await views(room);
			for (const id of ['2', '4', '5']) expect(at[id], id).toEqual(before[id]);
			expect(await refusals(a.side.bytes)).toEqual([]);
		},
	);

	it.each(orders(2))(
		'when one ungroups what the other puts in a new group (%i %i)',
		async (...who) => {
			const room = await start(
				[box('1', 4, 4), box('2', 7, 6), box('5', 2, 9)],
				[group('1', '2'), turn],
			);
			const [a, b] = who.map((i) => room.peers[i]!) as [LinkedPeer, LinkedPeer];
			const before = (await views(room)).at;
			await room.apart('offline', async () => {
				// Shape 5 joins the group that the other person takes apart.
				await room.edit(a, async (zip) => {
					const [file] = zip.file(/^visio\/pages\/page\d+\.xml$/);
					const xml = await file!.async('string');
					const own = /<Shape ID=["']5["'][^]*?<\/Shape>/.exec(xml)![0];
					const end = xml.lastIndexOf('</Shapes>', xml.lastIndexOf('</Shapes>') - 1);
					expect(end).toBeGreaterThan(0);
					zip.file(
						file!.name,
						xml.slice(0, end).replace(own, '') + own + xml.slice(end).replace(own, ''),
					);
				});
				await room.edit(b, [ungroup]);
			});
			const { at, parents } = await views(room);
			expect(parents).toMatchObject({ 1: '', 2: '', 5: '' });
			expect(at['1']).toEqual(before['1']);
		},
	);

	it('but a deleted group takes its members with it', async () => {
		const room = await start([box('1', 4, 4), box('2', 7, 6)], [group('1', '2')]);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.apart('offline', async () => {
			await room.edit(a, async (zip) => {
				const [file] = zip.file(/^visio\/pages\/page\d+\.xml$/);
				const xml = await file!.async('string');
				zip.file(file!.name, xml.replace(/<Shapes>[^]*<\/Shapes>/, '<Shapes></Shapes>'));
			});
			await room.edit(b, inside('1', { PinX: 1, PinY: 2 }));
		});
		expect((await views(room)).at).toEqual({});
	});
});

describe('shapes can still be moved', () => {
	const drawing = [[box('1', 4, 4), box('2', 7, 6)], [line]];
	const workable = async (room: Room) => {
		await views(room);
		for (const peer of room.peers) {
			expect(await staleLines(peer.side.bytes)).toEqual([]);
			expect(unsettled(peer.session.doc)).toEqual([]);
			expect(await refusals(peer.side.bytes)).toEqual([]);
		}
	};
	it.each(orders(2))('after two people moved the ends of a connector (%i %i)', async (...who) => {
		const room = await start(...drawing);
		await room.apart('offline', async () => {
			await room.edit(room.peers[who[0]!]!, [move('1', 2, 9)]);
			await room.edit(room.peers[who[1]!]!, [move('2', 9, 3)]);
		});
		await workable(room);
	});
	it.each(orders(3))('after a grouping and two moves at once (%i %i %i)', async (...who) => {
		const room = await startWith(3, ...drawing);
		await room.apart('offline', async () => {
			await room.edit(room.peers[who[0]!]!, [group('1', '2', '3')]);
			await room.edit(room.peers[who[1]!]!, [move('2', 9, 3)]);
			await room.edit(room.peers[who[2]!]!, [move('2', 3, 8)]);
		});
		await workable(room);
	});
	it.each(orders(2))('after a turned grouping and a move at once (%i %i)', async (...who) => {
		const room = await start(...drawing);
		await room.apart('offline', async () => {
			await room.edit(room.peers[who[0]!]!, [group('1', '2', '3'), turn]);
			await room.edit(room.peers[who[1]!]!, [move('1', 2, 9)]);
		});
		await workable(room);
	});
	it.each(orders(2))(
		'after one person takes a glued shape into another group (%i %i)',
		async (...who) => {
			const room = await start([box('1', 4, 4), box('2', 7, 6), box('5', 2, 9)], [line]);
			await room.apart('offline', async () => {
				await room.edit(room.peers[who[0]!]!, [groupAs('9', '1', '2', '3')]);
				await room.edit(room.peers[who[1]!]!, [groupAs('8', '2', '5')]);
			});
			await workable(room);
		},
	);
	it.each(orders(2))(
		'after one person deletes a shape the other groups (%i %i)',
		async (...who) => {
			const room = await start(...drawing);
			await room.apart('offline', async () => {
				await room.edit(room.peers[who[0]!]!, [group('1', '2', '3')]);
				await room.edit(room.peers[who[1]!]!, [{ ...on, type: 'delete-shape', shapeId: '2' }]);
			});
			await workable(room);
		},
	);
	it.each(orders(2))('after a new route and a move at once (%i %i)', async (...who) => {
		for (const route of ['right-angle', 'curved'] as const) {
			const room = await start(...drawing);
			await room.apart('offline', async () => {
				await room.edit(room.peers[who[0]!]!, [
					{ ...on, type: 'set-connector-route', shapeId: '3', route },
				]);
				await room.edit(room.peers[who[1]!]!, [move('1', 2, 9)]);
			});
			await workable(room);
		}
	});
	it.each(orders(2))('after both moved a shape of a routed connector (%i %i)', async (...who) => {
		for (const route of ['right-angle', 'curved'] as const) {
			const room = await start([box('1', 4, 4), box('2', 7, 6)], [{ ...line, route } as VisioEdit]);
			await room.apart('offline', async () => {
				await room.edit(room.peers[who[0]!]!, [move('1', 2, 9)]);
				await room.edit(room.peers[who[1]!]!, [move('2', 9, 3)]);
			});
			await workable(room);
		}
	});
});

describe('undoing a move after someone changed the group', () => {
	it('takes the shape back to where it was', async () => {
		const room = await start([box('1', 4, 4), box('2', 7, 6)], [group('1', '2'), turn]);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		await room.edit(a, [ungroup]);
		await room.settle();
		const before = (await views(room)).at['1'];
		await room.edit(b, [move('1', 8, 8)]);
		await room.settle();
		await room.replay(a, 'undo');
		await room.settle();
		expect((await views(room)).at['1']).toEqual({ x: 8, y: 8 });
		expect(await room.replay(b, 'undo')).toBe(true);
		await room.settle();
		expect((await views(room)).at['1']).toEqual(before);
		expect(await room.replay(b, 'redo')).toBe(true);
		await room.settle();
		expect((await views(room)).at['1']).toEqual({ x: 8, y: 8 });
	});
});
