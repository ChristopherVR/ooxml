// Links to one set of cached rows belong to the shapes. Losing one still leaves the shape
// marked DataLinked, so verify the next refresh and a drawing made by joining the room.
import { afterEach, describe, expect, it } from 'vitest';
import { createVsdx, editVsdx, type VisioEdit } from '../index';
import { joinFrom } from './test-support/doc-peers';
import { sharedDrawing } from './schema';
import { linkedPeers, type LinkedPeer } from './test-support/linked-peers';

const columns = [{ name: 'Name', label: 'Name', type: 'string' as const }];
const data: VisioEdit = {
	type: 'import-data-recordset',
	pageId: '0',
	name: 'servers.csv',
	columns,
	rows: [['Web'], ['Database']],
};
const refresh: VisioEdit = {
	type: 'refresh-data-recordset',
	pageId: '0',
	recordsetId: '1',
	columns,
	rows: [['New Web'], ['New Database']],
};
const box = (shapeId: string, x: number, pageId = '0'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId,
	x,
	y: 2,
	width: 2,
	height: 1,
});
const link = (shapeId: string, rowId = shapeId, pageId = '0', recordsetId = '1'): VisioEdit => ({
	type: 'link-data-rows',
	pageId,
	recordsetId,
	links: [{ shapeId, rowId }],
});
const unlink = (shapeId: string): VisioEdit => ({
	type: 'unlink-data-rows',
	pageId: '0',
	recordsetId: '1',
	shapeIds: [shapeId],
});
const page: VisioEdit = { type: 'insert-page', pageId: '1', afterPageId: '0', name: 'New page' };

let room: Awaited<ReturnType<typeof linkedPeers>>;
afterEach(() => room?.destroy());
async function open(edits: VisioEdit[] = [], released?: ReadonlySet<number>) {
	let bytes = (await editVsdx(await createVsdx(), [box('1', 2), box('2', 5)])).bytes;
	bytes = (await editVsdx(bytes, [data])).bytes;
	for (const edit of edits) bytes = (await editVsdx(bytes, [edit])).bytes;
	room = await linkedPeers(2, bytes, released);
	return room.peers as [LinkedPeer, LinkedPeer];
}
const show = async (peer: Pick<LinkedPeer['side'], 'model'>) => {
	const model = await peer.model();
	const links =
		model.dataRecordsets
			?.flatMap((set) => set.links.map((l) => [set.id, l.pageId, l.shapeId, l.rowId].join('/')))
			.sort() ?? [];
	const shapes = model.pages.flatMap((p) => p.shapes);
	return {
		links,
		values: shapes.map((s) => s.shapeData?.[0]?.value),
		linked: shapes.map((s) => s.shapeData?.[0]?.dataLinked),
	};
};
const check = async (...links: string[]) => {
	await room.settle();
	for (const p of room.peers) {
		expect(p.errors).toEqual([]);
		expect((await show(p.side)).links).toEqual(links);
	}
};

describe('sharing the links to a data recordset', () => {
	for (const mode of ['live', 'late', 'offline'] as const)
		it.each([false, true])(
			`${mode} keeps both links through refresh and a new join, swapped %s`,
			async (swapped) => {
				const [a, b] = await open();
				await room.apart(mode, async () => {
					await room.edit(a, [link(swapped ? '2' : '1')]);
					if (mode === 'live') await room.settle();
					await room.edit(b, [link(swapped ? '1' : '2')]);
				});
				const links = ['1/0/1/1', '1/0/2/2'];
				await check(...links);
				await room.edit(b, [refresh]);
				await check(...links);
				const joined = await joinFrom(a.session, 'fresh');
				const expected = { links, values: ['New Web', 'New Database'], linked: [true, true] };
				for (const side of [a.side, b.side, joined]) expect(await show(side)).toEqual(expected);
				await joined.edit({ type: 'rename-page', pageId: '0', name: 'Servers' });
				await joined.materialise();
				expect(await show(joined)).toEqual(expected);
			},
		);
	it.each(['late', 'offline'] as const)(
		'keeps two shapes on one row and undoes each change on its own (%s)',
		async (mode) => {
			const [a, b] = await open();
			await room.apart(mode, async () => {
				await room.edit(a, [link('1')]);
				await room.edit(b, [link('2', '1')]);
			});
			await check('1/0/1/1', '1/0/2/1');
			for (const peer of [a, b]) {
				expect(await room.replay(peer, 'undo')).toBe(true);
				await check(peer === a ? '1/0/2/1' : '1/0/1/1');
				expect(await room.replay(peer, 'redo')).toBe(true);
				await check('1/0/1/1', '1/0/2/1');
			}
			await room.edit(a, [refresh]);
			await check('1/0/1/1', '1/0/2/1');
			expect((await show(b.side)).values).toEqual(['New Web', 'New Web']);
		},
	);
	it('can unlink and relink different shapes without losing the other change', async () => {
		const [a, b] = await open([link('1'), link('2')]);
		await room.apart('offline', async () => {
			await room.edit(a, [unlink('1')]);
			await room.edit(b, [link('2', '1')]);
		});
		await check('1/0/2/1');
		expect(await room.replay(a, 'undo')).toBe(true);
		await check('1/0/1/1', '1/0/2/1');
		expect(await room.replay(b, 'undo')).toBe(true);
		await check('1/0/1/1', '1/0/2/2');
	});
	it('resolves two assignments of one shape to a single row on both peers', async () => {
		const [a, b] = await open();
		await room.apart('offline', async () => {
			await room.edit(a, [link('1')]);
			await room.edit(b, [link('1', '2')]);
		});
		await check('1/0/1/2');
		await room.edit(a, [refresh]);
		await check('1/0/1/2');
		expect((await show(a.side)).values[0]).toBe('New Database');
	});
	for (const mode of ['late', 'offline'] as const)
		it.each([false, true])(
			`${mode} keeps the linked flag consistent when an unlink competes with a relink, unlink last %s`,
			async (last) => {
				const [a, b] = await open([link('1')]);
				await room.apart(mode, async () => {
					await room.edit(a, [last ? link('1', '2') : unlink('1')]);
					await room.edit(b, [last ? unlink('1') : link('1', '2')]);
				});
				// The higher client id wins simultaneous edits and the later writer wins after delivery.
				await check(...(last ? [] : ['1/0/1/2']));
				for (const peer of room.peers) expect(!!(await show(peer.side)).linked[0]).toBe(!last);
			},
		);
	it.each(['shape', 'page'])(
		'does not retarget a link made while a %s disappears',
		async (kind) => {
			const [a, b] = await open([page, box('1', 3, '1')]);
			await room.apart('offline', async () => {
				await room.edit(a, [
					kind === 'shape'
						? { type: 'delete-shape', pageId: '1', shapeId: '1' }
						: { type: 'delete-page', pageId: '1' },
				]);
				await room.edit(b, [link('1', '1', '1')]);
			});
			await check();
			expect(await room.replay(a, 'undo')).toBe(true);
			await check('1/1/1/1');
		},
	);
	it.each(['shape', 'page'])('follows the right shape after a %s id collision', async (kind) => {
		const [a, b] = await open();
		const pageId = kind === 'shape' ? '0' : '1';
		await room.apart('offline', async () => {
			for (const [peer, row] of [
				[a, '1'],
				[b, '2'],
			] as const) {
				if (kind === 'page') await room.edit(peer, [{ ...page, name: 'Page ' + row }]);
				await room.edit(peer, [box('3', Number(row), pageId)]);
				await room.edit(peer, [link('3', row, pageId)]);
			}
		});
		await room.edit(a, [refresh]);
		await room.settle();
		for (const peer of [a.side, b.side, await joinFrom(a.session, 'late')]) {
			const model = await peer.model();
			const links = model.dataRecordsets![0]!.links;
			expect(links).toHaveLength(2);
			for (const { pageId, shapeId, rowId } of links) {
				const shape = model.pages
					.find((p) => p.id === pageId)!
					.shapes.find((s) => s.id === shapeId)!;
				expect(shape.rotation?.pinX ?? shape.transform[4]).toBe(Number(rowId));
				expect(shape.shapeData![0]!.value).toBe(rowId === '1' ? 'New Web' : 'New Database');
			}
		}
	});
	it('deleting a linked shape does not undo a concurrent relink elsewhere', async () => {
		const [a, b] = await open([link('1'), link('2')]);
		await room.apart('offline', async () => {
			await room.edit(a, [link('2', '1')]);
			await room.edit(b, [{ type: 'delete-shape', pageId: '0', shapeId: '1' }]);
		});
		await check('1/0/2/1');
		expect(await room.replay(b, 'undo')).toBe(true);
		await check('1/0/1/1', '1/0/2/1');
	});
	it('keeps links of the same shape in different recordsets independent', async () => {
		const [a, b] = await open([
			{ ...data, name: 'owners.csv', columns: [{ name: 'Owner', label: 'Owner', type: 'string' }] },
		]);
		await room.apart('offline', async () => {
			await room.edit(b, [link('1')]);
			await room.edit(a, [link('1', '2', '0', '2')]);
		});
		await check('1/0/1/1', '2/0/1/2');
		await room.edit(b, [{ type: 'delete-data-recordset', pageId: '0', recordsetId: '1' }]);
		await check('2/0/1/2');
		await room.edit(b, [{ type: 'delete-data-recordset', pageId: '0', recordsetId: '2' }]);
		await check();
		expect(sharedDrawing(a.session.doc).rowMaps.size).toBe(0);
		await room.edit(b, [data]);
		await check();
	});
	it.each([0, 1])(
		'respects changes by a released writer and keeps an earlier link on undo (peer %i)',
		async (index) => {
			const peers = await open([link('1')], new Set([index]));
			const current = peers[1 - index]!,
				prior = peers[index]!;
			await room.edit(current, [link('2')]);
			await check('1/0/1/1', '1/0/2/2');
			expect(await room.replay(current, 'undo')).toBe(true);
			await check('1/0/1/1');
			await room.edit(prior, [unlink('1')]);
			await check();
			await room.edit(prior, [link('1', '2')]);
			await check('1/0/1/2');
			await room.edit(current, [link('2')]);
			await check('1/0/1/2', '1/0/2/2');
			expect(await room.replay(current, 'undo')).toBe(true);
			await check('1/0/1/2');
		},
	);
	it('keeps concurrent relinks by two current peers in an older room', async () => {
		const initial = (await editVsdx(await createVsdx(), [box('1', 2), box('2', 5)])).bytes;
		const bytes = (await editVsdx(initial, [data, link('1'), link('2')])).bytes;
		room = await linkedPeers(3, bytes, new Set([0]));
		const [, a, b] = room.peers;
		await room.apart('offline', async () => {
			await room.edit(a!, [link('1', '2')]);
			await room.edit(b!, [link('2', '1')]);
		});
		await check('1/0/1/2', '1/0/2/1');
		await room.replay(a!, 'undo');
		await check('1/0/1/1', '1/0/2/1');
	});
	it('preserves extra row attributes and other XML while concurrent links merge', async () => {
		const [a, b] = await open([box('3', 7), link('1')]);
		const path = 'visio/data/recordsets.xml';
		const note =
			'<Audit><RowMap RowID="9" PageID="8" ShapeID="7"/></Audit><x:RowMap xmlns:x="urn:extra" RowID="9" PageID="8" ShapeID="7"/>';
		await room.edit(a, async (zip) => {
			const text = await zip.file(path)!.async('string');
			zip.file(
				path,
				text
					.replace('<RowMap ', '<RowMap Trace="1&amp;2" ')
					.replace('</DataRecordSet>', note + '</DataRecordSet>'),
			);
		});
		await room.settle();
		await room.apart('late', async () => {
			await room.edit(b, [link('2')]);
			await room.edit(a, [link('3', '1')]);
		});
		await check('1/0/1/1', '1/0/2/2', '1/0/3/1');
		for (const peer of [a.side, b.side, await joinFrom(a.session, 'late')]) {
			const xml = await peer.text(path);
			expect(xml).toContain('Trace="1&amp;2"');
			expect(xml).toContain(note);
		}
	});
});
