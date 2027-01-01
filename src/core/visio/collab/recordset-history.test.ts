import { describe, expect, it } from 'vitest';
import { linkedPeers, type LinkedPeer } from './test-support/linked-peers';
import { joinFrom } from './test-support/doc-peers';
import {
	initial,
	link,
	moved,
	refresh,
	seed,
	shared,
	table,
	target,
} from './test-support/recordsets';

describe('shared imports, undo and older rooms', () => {
	it('keeps workbook sources, existing links and package relationships through import undo', async () => {
		const room = await linkedPeers(3, await seed(initial));
		const [a, b, c] = room.peers as [LinkedPeer, LinkedPeer, LinkedPeer];
		try {
			await room.apart('offline', async () => {
				await room.edit(a, [link('1')]);
				await room.edit(b, [table('first', [['A', 'one']], 'one.xlsx'), link('2', '2')]);
				await room.edit(c, [table('second', [['A', 'two']], 'two.xlsx')]);
			});
			const joined = await shared(room);
			expect(joined.sets).toMatchObject([
				{ name: 'db', links: target('1', '1') },
				{
					name: 'first',
					connection: { connectionString: expect.stringContaining('one.xlsx') },
					links: target('2', '1'),
				},
				{
					name: 'second',
					connection: { connectionString: expect.stringContaining('two.xlsx') },
					links: [],
				},
			]);
			expect(new Set(joined.sets!.map((s) => s.id)).size).toBe(3);
			const rels = await a.side.text('visio/data/_rels/recordsets.xml.rels');
			const types = await a.side.text('[Content_Types].xml');
			for (const n of [1, 2, 3]) {
				expect(rels).toContain('Target="data' + n + '.xml"');
				expect(types).toContain('PartName="/visio/data/data' + n + '.xml"');
			}
			expect(await room.replay(c, 'undo')).toBe(true);
			const kept = await shared(room);
			expect(kept.sets?.map((s) => s.name)).toEqual(['db', 'first']);
			expect(kept.shapes).toEqual(joined.shapes);
			expect(await room.replay(c, 'redo')).toBe(true);
			expect(await shared(room)).toEqual(joined);
		} finally {
			room.destroy();
		}
	});
	it('undoes only the first import with the second already published before a rebuild', async () => {
		const room = await linkedPeers(2, await seed());
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('late', async () => {
				await room.edit(a, [initial, link('1')]);
				await room.edit(b, [table('two', [['B', 'two']]), link('2')]);
			});
			const joined = await shared(room);
			expect(joined.sets).toHaveLength(2);
			expect(await room.replay(a, 'undo')).toBe(true);
			const undone = await shared(room);
			expect(undone.sets).toEqual([joined.sets![1]]);
			expect(undone.shapes[1]).toEqual(joined.shapes[1]);
			expect(await room.replay(a, 'redo')).toBe(true);
			expect(await shared(room)).toEqual(joined);
		} finally {
			room.destroy();
		}
	});
	it('preserves an explicit relink to the same row number in the refresh transaction', async () => {
		const room = await linkedPeers(2, await seed(initial, link('1')));
		try {
			await room.edit(room.peers[0]!, [refresh('1', moved), link('1')]);
			const joined = await shared(room);
			expect(joined.sets![0]!.links).toEqual(target('1', '1'));
			expect(joined.shapes[0]).toEqual([
				['B', true],
				['new b', true],
			]);
		} finally {
			room.destroy();
		}
	});
	it('does not report a valid refresh, ordinary lost row, deliberate unlink or removal', async () => {
		const room = await linkedPeers(2, await seed(initial, link('1'), link('2')));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			for (const edit of [
				refresh('1', moved),
				{ type: 'unlink-data-rows' as const, pageId: '0', recordsetId: '1', shapeIds: ['1'] },
				refresh('1', [['B', 'moved']]),
				{ type: 'delete-data-recordset' as const, pageId: '0', recordsetId: '1' },
			]) {
				await room.edit(a, [edit]);
				await room.settle();
			}
			expect(a.conflicts).toEqual([]);
			expect(b.conflicts).toEqual([]);
		} finally {
			room.destroy();
		}
	});
	it('ignores the former target of a link on a deleted shape', async () => {
		const room = await linkedPeers(2, await seed(initial));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('offline', async () => {
				await room.edit(a, [refresh('1', [['B', 'new']])]);
				await room.edit(a, [{ type: 'delete-shape', pageId: '0', shapeId: '1' }]);
				await room.edit(b, [link('1')]);
			});
			expect(a.conflicts).toEqual([]);
			expect(b.conflicts).toEqual([]);
		} finally {
			room.destroy();
		}
	});
	it('keeps a refresh of only the cache by a prior writer', async () => {
		const room = await linkedPeers(2, await seed(initial), new Set([1]));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.edit(b, async (zip) => {
				const name = 'visio/data/data1.xml';
				const cache = await zip.file(name)!.async('string');
				zip.file(name, cache.replace('c2="old"', 'c2="fresh"'));
			});
			expect((await shared(room)).sets![0]!.rows[0]).toEqual(['A', 'fresh']);
			await room.edit(a, [link('1')]);
			expect((await shared(room)).shapes[0]).toEqual([
				['A', true],
				['fresh', true],
			]);
		} finally {
			room.destroy();
		}
	});
	it('detaches a collaborator’s link while an import is undone', async () => {
		const room = await linkedPeers(2, await seed());
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.edit(a, [initial]);
			await room.settle();
			await room.edit(b, [link('1')]);
			const linked = await shared(room);
			expect(await room.replay(a, 'undo')).toBe(true);
			const undone = await shared(room);
			expect(undone.sets ?? []).toEqual([]);
			for (const peer of room.peers) expect(peer.conflicts).toEqual([]);
			expect(undone.shapes[0]).toEqual([
				['A', false],
				['old', false],
			]);
			expect(await room.replay(a, 'redo')).toBe(true);
			expect(await shared(room)).toEqual(linked);
		} finally {
			room.destroy();
		}
	});
	it('shares a common baseline for current peers joining a room created by a prior release', async () => {
		const room = await linkedPeers(3, await seed(initial), new Set([0]));
		const [, a, b] = room.peers;
		try {
			await room.apart('offline', async () => {
				await room.edit(a!, [refresh('1', moved)]);
				await room.edit(b!, [link('1')]);
			});
			await room.settle();
			for (const side of [a!.side, b!.side, await joinFrom(a!.session, 'late')]) {
				const model = await side.model();
				expect(model.dataRecordsets?.[0]?.links).toEqual(target('1', '2'));
				expect(model.pages[0]!.shapes[0]!.shapeData?.map((p) => p.value)).toEqual(['A', 'new a']);
			}
		} finally {
			room.destroy();
		}
	});
});
