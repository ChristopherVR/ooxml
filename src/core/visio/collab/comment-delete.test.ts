// The comments of a shape go with it in a room, and one undo brings both back.
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from '../edit';
import { cell, fixture, rectangle, shape } from '../test-fixtures';
import { type LinkedPeer, linkedPeers } from './test-support/linked-peers';

const box = (id: string, x: number) =>
	shape(
		id,
		cell('PinX', x) + cell('PinY', 2) + cell('Width', 1) + cell('Height', 1) + rectangle,
		'Type="Shape"',
	);
const note = (shapeId: string): VisioEdit => ({
	type: 'add-comment',
	pageId: '0',
	shapeId,
	author: 'Ada',
	text: `on ${shapeId}`,
	date: '2026-12-22T00:00:00Z',
});
const drawing = async () =>
	(
		await editVsdx(
			await fixture({
				pages: [{ id: '0', contents: `<Shapes>${box('1', 1)}${box('2', 4)}</Shapes>` }],
			}),
			[note('1'), note('2')],
		)
	).bytes;
const read = async (peer: LinkedPeer) => {
	const model = await peer.side.model();
	return {
		shapes: model.pages[0]!.shapes.map((item) => item.id),
		comments: model.comments?.map((item) => item.text),
	};
};

describe('comments of a shape deleted in a room', () => {
	it('go with it, and come back with one undo', async () => {
		const room = await linkedPeers(2, await drawing());
		try {
			const [a, b] = room.peers as [LinkedPeer, LinkedPeer];
			await room.edit(a, [{ type: 'delete-shape', pageId: '0', shapeId: '2' }]);
			await room.settle();
			for (const peer of [a, b])
				expect(await read(peer)).toEqual({ shapes: ['1'], comments: ['on 1'] });
			await a.binding.undo();
			await room.settle();
			for (const peer of [a, b])
				expect(await read(peer)).toEqual({ shapes: ['1', '2'], comments: ['on 1', 'on 2'] });
		} finally {
			room.destroy();
		}
	});
});
