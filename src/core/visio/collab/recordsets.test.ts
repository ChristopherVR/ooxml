import { describe, expect, it } from 'vitest';
import { linkedPeers, type LinkedPeer } from './test-support/linked-peers';
import {
	pageId,
	columns,
	initial,
	link,
	moved,
	refresh,
	seed,
	shared,
	table,
	target,
} from './test-support/recordsets';

describe('a link keeps the table and row chosen by its author', () => {
	for (const scenario of ['reorder', 'new'] as const)
		for (const reversed of [false, true])
			for (const timing of ['offline', 'late'] as const)
				it(`${scenario}, reversed ${reversed}, ${timing}`, async () => {
					const room = await linkedPeers(
						2,
						scenario === 'new' ? await seed() : await seed(initial),
					);
					const a = room.peers[reversed ? 1 : 0]!,
						b = room.peers[reversed ? 0 : 1]!;
					try {
						await room.apart(timing, async () => {
							if (scenario === 'new') {
								await room.edit(a, [table('first', [['Foo', 'one']])]);
								await room.edit(a, [link('1')]);
								await room.edit(b, [table('second', [['Bar', 'two']])]);
								await room.edit(b, [link('2')]);
							} else {
								await room.edit(a, [refresh('1', moved)]);
								await room.edit(b, [link('1')]);
							}
						});
						const joined = await shared(room);
						if (scenario === 'reorder') {
							expect(joined.sets).toMatchObject([
								{ name: 'db', rows: moved, links: target('1', '2') },
							]);
							expect(joined.shapes[0]).toEqual([
								['A', true],
								['new a', true],
							]);
							await room.edit(a, [refresh('1', moved)]);
							expect(await shared(room)).toEqual(joined);
						} else {
							expect(joined.sets).toMatchObject([
								{ name: 'first', rows: [['Foo', 'one']], links: target('1', '1') },
								{ name: 'second', rows: [['Bar', 'two']], links: target('2', '1') },
							]);
							const [one, two] = joined.sets!;
							expect(one!.id).not.toBe(two!.id);
							expect(joined.shapes).toEqual([
								[
									['Foo', true],
									['one', true],
								],
								[
									['Bar', true],
									['two', true],
								],
							]);
							await room.edit(a, [refresh(one!.id, [['Foo', 'fresh one']])]);
							await room.settle();
							await room.edit(b, [refresh(two!.id, [['Bar', 'fresh two']])]);
							const final = await shared(room);
							expect(final.shapes).toEqual([
								[
									['Foo', true],
									['fresh one', true],
								],
								[
									['Bar', true],
									['fresh two', true],
								],
							]);
							expect(final.sets?.map((s) => s.links)).toEqual([target('1', '1'), target('2', '1')]);
						}
					} finally {
						room.destroy();
					}
				});
	it('retains another link and follows the newly selected row across a concurrent refresh', async () => {
		const room = await linkedPeers(2, await seed(initial, link('1'), link('2')));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('offline', async () => {
				await room.edit(a, [refresh('1', moved)]);
				await room.edit(b, [link('2', '1', '2')]);
			});
			const joined = await shared(room);
			expect(joined.sets![0]!.links).toEqual([...target('1', '2'), ...target('2', '1')]);
			expect(joined.shapes).toEqual([
				[
					['A', true],
					['new a', true],
				],
				[
					['B', true],
					['new b', true],
				],
			]);
			expect(await room.replay(b, 'undo')).toBe(true);
			expect((await shared(room)).sets![0]!.links).toEqual([
				...target('1', '2'),
				...target('2', '2'),
			]);
			expect(await room.replay(b, 'redo')).toBe(true);
			expect(await shared(room)).toEqual(joined);
		} finally {
			room.destroy();
		}
	});
	it('matches by position only when no key was chosen', async () => {
		const room = await linkedPeers(
			2,
			await seed({
				type: 'import-data-recordset',
				pageId,
				name: 'plain',
				columns,
				rows: [['A', 'old']],
			}),
		);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('late', async () => {
				await room.edit(a, [refresh('1', moved)]);
				await room.edit(b, [link('1')]);
			});
			const joined = await shared(room);
			expect(joined.sets![0]!.links).toEqual(target('1', '1'));
			for (const peer of room.peers) expect(peer.conflicts).toEqual([]);
			expect(joined.shapes[0]).toEqual([
				['B', true],
				['new b', true],
			]);
		} finally {
			room.destroy();
		}
	});
	it('keeps a field linked when another table loses its matching row', async () => {
		const room = await linkedPeers(
			2,
			await seed(initial, table('other', [['A', 'different']]), link('1')),
		);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('late', async () => {
				await room.edit(a, [refresh('2', [['B', 'new']])]);
				await room.edit(b, [link('1', '2')]);
			});
			const joined = await shared(room);
			expect(joined.sets?.map((s) => s.links)).toEqual([target('1', '1'), []]);
			for (const peer of room.peers) expect(peer.conflicts).toEqual([]);
			expect(joined.shapes[0]).toEqual([
				['A', true],
				['old', true],
			]);
		} finally {
			room.destroy();
		}
	});
	it('clears a renamed column’s stale link flag and accepts the new field on refresh', async () => {
		const room = await linkedPeers(2, await seed(initial));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		const update = {
			type: 'refresh-data-recordset' as const,
			pageId,
			recordsetId: '1',
			rows: moved,
			columns: [columns[0]!, { name: 'Title', label: 'Title', type: 'string' as const }],
		};
		try {
			await room.apart('late', async () => {
				await room.edit(a, [update]);
				await room.edit(b, [link('1')]);
			});
			const joined = await shared(room);
			expect(joined.sets![0]!.links).toEqual(target('1', '2'));
			expect(joined.shapes[0]).toEqual([
				['A', true],
				['old', false],
			]);
			await room.edit(a, [update]);
			expect((await shared(room)).shapes[0]).toEqual([
				['A', true],
				['old', false],
				['new a', true],
			]);
		} finally {
			room.destroy();
		}
	});
	it('reports a batch of missed assignments once after a refresh removes a key', async () => {
		const room = await linkedPeers(2, await seed(initial));
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('late', async () => {
				await room.edit(a, [refresh('1', [['', 'blank']])]);
				await room.edit(b, [link('1'), link('2')]);
			});
			const expected = ['1', '2'].map((shapeId) => ({ recordsetId: '1', pageId, shapeId }));
			for (const peer of room.peers) expect(peer.conflicts).toEqual([expected]);
		} finally {
			room.destroy();
		}
	});
	it('does not guess which of two old rows sharing a key was meant', async () => {
		const room = await linkedPeers(
			2,
			await seed(
				table('db', [
					[' A ', 'old'],
					['A', 'other'],
				]),
			),
		);
		const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
		try {
			await room.apart('late', async () => {
				await room.edit(b, [link('1')]);
				await room.edit(a, [refresh('1', moved)]);
			});
			const joined = await shared(room);
			for (const peer of room.peers)
				expect(peer.conflicts).toEqual([[{ recordsetId: '1', pageId, shapeId: '1' }]]);
			expect(joined.sets![0]!.links).toEqual([]);
			expect(joined.shapes[0]).toEqual([
				[' A ', false],
				['old', false],
			]);
		} finally {
			room.destroy();
		}
	});
	for (const rows of [
		[['B', 'other']],
		[
			['A', 'first'],
			['A', 'second'],
		],
	])
		it(`detaches an unmatched link after a refresh with ${rows.length} rows`, async () => {
			const room = await linkedPeers(2, await seed(initial));
			const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
			try {
				await room.apart('offline', async () => {
					await room.edit(a, [refresh('1', rows)]);
					await room.edit(b, [link('1')]);
				});
				const joined = await shared(room);
				expect(joined.sets![0]!.links).toEqual([]);
				expect(joined.shapes[0]).toEqual([
					['A', false],
					['old', false],
				]);
				await room.edit(a, [refresh('1', moved)]);
				expect((await shared(room)).shapes[0]).toEqual(joined.shapes[0]);
				await room.edit(b, [{ type: 'rename-page', pageId, name: 'After' }]);
				await room.settle();
				for (const peer of room.peers)
					expect(peer.conflicts).toEqual([[{ recordsetId: '1', pageId, shapeId: '1' }]]);
			} finally {
				room.destroy();
			}
		});
});
