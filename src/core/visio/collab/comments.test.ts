// Comments of a shared drawing merge one by one: nobody's write or undo costs another's comment.
import { afterEach, describe, expect, it } from 'vitest';
import type { VisioEdit } from '../edit';
import { cell, fixture, rectangle, shape } from '../test-fixtures';
import { sharedDrawing } from './index';
import { type LinkedPeer, linkedPeers } from './test-support/linked-peers';

const box = (id: string, x: number) =>
	shape(
		id,
		cell('PinX', x) + cell('PinY', 2) + cell('Width', 1) + cell('Height', 1) + rectangle,
		'Type="Shape"',
	);
const drawing = () =>
	fixture({ pages: [{ id: '0', contents: `<Shapes>${box('1', 1)}${box('2', 4)}</Shapes>` }] });
let minute = 0;
const note = (author: string, text: string, shapeId = '1'): VisioEdit => ({
	type: 'add-comment',
	pageId: '0',
	shapeId,
	author,
	text,
	date: new Date(Date.UTC(2026, 11, 22, 0, minute++)).toISOString(),
});
const comments = async (peer: LinkedPeer) => (await peer.side.model()).comments ?? [];
const texts = async (peer: LinkedPeer) => (await comments(peer)).map((item) => item.text).sort();
const remove = async (peer: LinkedPeer, text: string): Promise<VisioEdit[]> => [
	{
		type: 'delete-comment',
		pageId: '0',
		commentId: (await comments(peer)).find((item) => item.text === text)!.id,
	},
];

let room: Awaited<ReturnType<typeof linkedPeers>> | undefined;
afterEach(() => {
	room?.destroy();
	room = undefined;
});
async function open(released: ReadonlySet<number> = new Set()) {
	room = await linkedPeers(2, await drawing(), released);
	const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
	return { room, a, b };
}
const both = async (expected: string[]) => {
	for (const peer of room!.peers) expect(await texts(peer)).toEqual([...expected].sort());
};

describe('comments in a shared drawing', () => {
	it('keeps what two people add at the same moment, with their own names', async () => {
		const { room, a, b } = await open();
		await room.apart('offline', async () => {
			await room.edit(a, [note('Ada', 'from a')]);
			await room.edit(b, [note('Bo', 'from b', '2')]);
		});
		await both(['from a', 'from b']);
		for (const peer of [a, b]) {
			const found = await comments(peer);
			expect(new Set(found.map((item) => item.id)).size).toBe(2);
			expect(found.find((item) => item.text === 'from a')).toMatchObject({
				author: 'Ada',
				shapeId: '1',
			});
			expect(found.find((item) => item.text === 'from b')).toMatchObject({
				author: 'Bo',
				shapeId: '2',
			});
		}
	});

	it('merges a deletion with an addition made at the same moment', async () => {
		const { room, a, b } = await open();
		await room.edit(a, [note('Ada', 'one')]);
		await room.edit(a, [note('Ada', 'two')]);
		await room.settle();
		const gone = await remove(a, 'one');
		await room.apart('offline', async () => {
			await room.edit(a, gone);
			await room.edit(b, [note('Bo', 'three')]);
		});
		await both(['two', 'three']);
	});

	it('takes back only its own comment, also when that was the first of the drawing', async () => {
		const { room, a, b } = await open();
		await room.edit(a, [note('Ada', 'first')]);
		await room.settle();
		await room.edit(b, [note('Bo', 'second')]);
		await room.settle();
		await room.replay(a, 'undo');
		await room.settle();
		await both(['second']);
		await room.replay(a, 'redo');
		await room.settle();
		await both(['first', 'second']);
	});

	it('brings a deleted comment back after someone else has added one', async () => {
		const { room, a, b } = await open();
		await room.edit(b, [note('Bo', 'kept')]);
		await room.settle();
		await room.edit(a, await remove(a, 'kept'));
		await room.settle();
		await room.edit(b, [note('Bo', 'later')]);
		await room.settle();
		await room.replay(a, 'undo');
		await room.settle();
		await both(['kept', 'later']);
	});

	it('hides a comment made on a shape while it was deleted, until the shape is back', async () => {
		const { room, a, b } = await open();
		await room.edit(a, [note('Ada', 'old', '2')]);
		await room.settle();
		await room.apart('offline', async () => {
			await room.edit(a, [{ type: 'delete-shape', pageId: '0', shapeId: '2' }]);
			await room.edit(b, [note('Bo', 'meanwhile', '2')]);
		});
		await both([]);
		await room.replay(a, 'undo');
		await room.settle();
		await both(['old', 'meanwhile']);
	});

	it('adds what an earlier release has not seen to the comments that release writes', async () => {
		const { room, a, b } = await open(new Set([1]));
		await room.edit(a, [note('Ada', 'start')]);
		await room.settle();
		await room.apart('offline', async () => {
			await room.edit(a, [note('Ada', 'new')]);
			await room.edit(b, [note('Bo', 'released')]);
		});
		expect(await texts(a)).toEqual(['new', 'released', 'start']);
		await room.edit(a, [note('Ada', 'after')]);
		await room.settle();
		// The next comment writes the whole part again, which is all that release reads.
		await both(['start', 'new', 'released', 'after']);
	});

	it('starts afresh after the comments part has gone', async () => {
		const { room, a, b } = await open();
		const plain = await drawing();
		await room.edit(a, [note('Ada', 'gone')]);
		await room.settle();
		await room.edit(a, { bytes: async () => plain });
		await room.settle();
		await both([]);
		await room.edit(b, [note('Bo', 'fresh')]);
		await room.settle();
		await both(['fresh']);
	});

	it('leaves out an entry that is not one comment', async () => {
		const { room, a } = await open();
		await room.edit(a, [note('Ada', 'good')]);
		await room.settle();
		const map = sharedDrawing(a.session.doc).comments;
		a.session.doc.transact(() => {
			map.set('bad 1', { x: '<CommentEntry PageID="0"/></CommentList><X/>', a: '' });
			map.set('bad 2', { x: '<Shape ID="9"/>', a: '' });
			map.set('bad 3', 7);
		}, 'test');
		await room.settle();
		await both(['good']);
	});
});
