// A picture entry whose path or type is not allowed: told once, and never taken out of the room.
import { afterEach, expect, it } from 'vitest';
import type { LeftOutValue } from '../../collab/refusal';
import { createVsdx } from '../index';
import { MEDIA } from './schema';
import { createRoom, published, settle } from './test-support/peers';

const rooms: ReturnType<typeof createRoom>[] = [];
afterEach(() => {
	for (const room of rooms.splice(0)) room.destroy();
});

const BAD = { path: 'visio/document.xml', hash: 'h', ct: 'image/png', d: true };
const rect = { type: 'create-rectangle', pageId: '0', y: 2, width: 1, height: 1 } as const;

async function pair() {
	const room = createRoom();
	rooms.push(room);
	const told: LeftOutValue[][] = [];
	const a = room.join('Ada', await createVsdx(), { onLeftOut: (values) => told.push([...values]) });
	await published(a);
	const b = room.join('Grace');
	await settle(a, b);
	return { room, a, b, told };
}

it('tells each new omission once and leaves the entries in the room', async () => {
	const { a, b, told } = await pair();
	const media = b.session.doc.getMap(MEDIA);
	expect(told).toEqual([]);

	media.set('h|one', BAD);
	await settle(a, b);
	expect(told).toEqual([[{ part: 'media', field: 'entry' }]]);

	// Neither a later remote change nor an edit of this peer tells it again or removes it.
	await b.side.edit({ ...rect, shapeId: '1', x: 1 });
	await settle(a, b);
	await a.side.edit({ ...rect, shapeId: '2', x: 3 });
	await settle(a, b);
	expect(told).toHaveLength(1);
	expect(a.session.doc.getMap(MEDIA).get('h|one')).toEqual(BAD);
	expect(media.get('h|one')).toEqual(BAD);

	media.set('h|two', { ...BAD, path: 'visio/media/x.png', ct: 'image/png"/><Override' });
	await settle(a, b);
	expect(told).toHaveLength(2);
	expect(told[1]).toHaveLength(1);
	expect(a.errors).toEqual([]);
});

it('tells a peer that joins later what it does not get', async () => {
	const { room, a, b } = await pair();
	b.session.doc.getMap(MEDIA).set('h|one', BAD);
	await settle(a, b);
	const told: unknown[] = [];
	const late = room.join('Linus', undefined, { onLeftOut: (values) => told.push(values) });
	await settle(a, b, late);
	expect(told).toHaveLength(1);
	expect(late.session.doc.getMap(MEDIA).get('h|one')).toEqual(BAD);
});
