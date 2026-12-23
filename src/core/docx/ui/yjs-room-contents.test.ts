import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { Schema } from 'prosemirror-model';
import { markSpecs } from './schema-marks';
import { asFromRoom, wordRoomContents, wordRoomHasAll, wordRoomStarted } from './yjs-room-contents';

const roomWith = (update?: Uint8Array) => {
	const doc = new Y.Doc();
	if (update) Y.applyUpdate(doc, update);
	return { doc };
};
const write = ({ doc }: { doc: Y.Doc }, text: string) => doc.getText('text').insert(0, text);

describe('whether a room has what a document had', () => {
	it('is so once everything reached it, whatever others do to it then', () => {
		const mine = roomWith();
		write(mine, 'one');
		const later = roomWith(Y.encodeStateAsUpdate(mine.doc));
		write(mine, 'two');
		const contents = wordRoomContents(mine);
		expect(wordRoomHasAll(later, contents)).toBe(false);
		Y.applyUpdate(later.doc, Y.encodeStateAsUpdate(mine.doc));
		later.doc.getText('text').delete(0, 6);
		write(later, 'three');
		expect(wordRoomHasAll(later, contents)).toBe(true);
	});

	it('is not so while something is there that was deleted', () => {
		const mine = roomWith();
		write(mine, 'one two');
		const other = roomWith(Y.encodeStateAsUpdate(mine.doc));
		mine.doc.getText('text').delete(0, 4);
		// Nothing was written since: only what is deleted tells them apart.
		const contents = wordRoomContents(mine);
		expect(wordRoomHasAll(other, contents)).toBe(false);
		other.doc.getText('text').delete(0, 2);
		expect(wordRoomHasAll(other, contents)).toBe(false);
		// All of it in more than one go, and more than that.
		other.doc.getText('text').delete(0, 3);
		expect(other.doc.getText('text').toString()).toBe('wo');
		expect(wordRoomHasAll(other, contents)).toBe(true);
		expect(wordRoomHasAll(mine, wordRoomContents(other))).toBe(false);
	});

	it('is not so in another room, also one of the same name with the same text', () => {
		const [mine, other] = [roomWith(), roomWith()];
		for (const room of [mine, other]) write(room, 'one');
		expect(wordRoomHasAll(other, wordRoomContents(mine))).toBe(false);
		expect(wordRoomHasAll(other, wordRoomContents(roomWith()))).toBe(true);
	});
});

it('says whether somebody put a document in a room', () => {
	const room = roomWith();
	expect(wordRoomStarted(room)).toBe(false);
	room.doc.getMap('docx:identity').set('documentId', 'x');
	expect(wordRoomStarted(room)).toBe(true);
});

it('gives a document back as a room does that starts with it', () => {
	const schema = new Schema({
		nodes: {
			doc: { content: 'paragraph+', attrs: { pageColor: { default: null } } },
			paragraph: { content: 'text*' },
			text: {},
		},
		marks: markSpecs,
	});
	const doc = schema.node('doc', { pageColor: 'FF0000' }, [
		schema.node('paragraph', null, schema.text('one')),
	]);
	const comment = { id: 'c', author: 'Ada', text: 'x', resolved: true };
	const read = asFromRoom(doc, [comment]);
	expect(read.doc.toJSON()).toEqual(doc.toJSON());
	expect(read.comments).toEqual([comment]);
});
