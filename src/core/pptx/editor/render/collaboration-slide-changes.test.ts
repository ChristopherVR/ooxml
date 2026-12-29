import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import {
	fingerprintRoomSlides,
	noteSlideAuthor,
	roomsOfDeck,
	slideAuthor,
	slideIdsOfEvents,
	YDOC_CHANGES_KEY,
} from './collaboration-slide-changes';
import { writeSlidesToYDoc, type YDocLike, type YjsFactories } from './collaboration-sync';

const factories: YjsFactories = {
	createMap: () => new Y.Map() as never,
	createArray: () => new Y.Array() as never,
	createText: () => new Y.Text() as never,
};

const slide = (id: string, extra: Partial<PptxSlide> = {}): PptxSlide => ({
	id,
	rId: `r${id}`,
	slideNumber: 1,
	elements: [{ id: 'e', type: 'text', x: 0, y: 0, width: 9, height: 9, text: 'a' } as PptxElement],
	...extra,
});

function room(slides: PptxSlide[]) {
	const doc = new Y.Doc();
	writeSlidesToYDoc(slides, doc as unknown as YDocLike, factories);
	return { doc, like: doc as unknown as YDocLike };
}

const parts = (slides: PptxSlide[]) => fingerprintRoomSlides(room(slides).like)[0]!.parts;

describe('fingerprints of a room', () => {
	it('are the same for every participant of the same state', () => {
		const { doc, like } = room([slide('a'), slide('b')]);
		const other = new Y.Doc();
		Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
		expect(fingerprintRoomSlides(other as unknown as YDocLike)).toStrictEqual(
			fingerprintRoomSlides(like),
		);
	});

	it('tell objects, notes and settings apart, and leave comments and positions out', () => {
		const base = parts([slide('a')]);
		const comments = [{ id: 'c', text: 'x', author: 'Ada' }];
		expect(parts([slide('a', { slideNumber: 4, comments, rId: 'r9' })])).toStrictEqual(base);
		const notes = parts([slide('a', { notes: 'say this' })]);
		expect([notes.objects === base.objects, notes.notes === base.notes]).toStrictEqual([
			true,
			false,
		]);
		expect(parts([slide('a', { hidden: true })]).settings).not.toBe(base.settings);
		const moved = slide('a');
		moved.elements[0]!.x = 5;
		expect(parts([moved]).objects).not.toBe(base.objects);
	});

	it('do not change with the random id of a picture, only with its file', () => {
		const picture = (token: string) => slide('a', { backgroundImage: `ooxml-media:${token}` });
		const of = (token: string, bytes: number) => {
			const { doc, like } = room([picture(token)]);
			doc.getMap('pptx:media').set(token, { t: 'image/png', b: new Uint8Array(bytes) });
			return fingerprintRoomSlides(like)[0]!.parts.settings;
		};
		expect(of('aaaa', 4)).toBe(of('bbbb', 4));
		expect(of('aaaa', 4)).not.toBe(of('aaaa', 5));
	});

	it('name the slides a change from the room touched', () => {
		const { like } = room([slide('a'), slide('b')]);
		const ids: string[] = [];
		const array = like.getArray('pptx:slides');
		array.observeDeep((events) => ids.push(...slideIdsOfEvents(like, events)));
		(array.get(1) as Y.Map<unknown>).set('backgroundColor', '#000000');
		const added = new Y.Map();
		added.set('id', 'c');
		array.push([added]);
		expect(ids).toStrictEqual(['b', 'c']);
	});

	it('believe a note of who changed a slide only while the slide is as noted', () => {
		const { doc, like } = room([slide('a')]);
		const [first] = fingerprintRoomSlides(like);
		expect(slideAuthor(like, first!)).toBeUndefined();
		noteSlideAuthor(like, [first!], 'Ada <b>', 'test');
		expect(slideAuthor(like, first!)).toBe('Ada');
		(like.getArray('pptx:slides').get(0) as Y.Map<unknown>).set('hidden', true);
		expect(slideAuthor(like, fingerprintRoomSlides(like)[0]!)).toBeUndefined();
		doc.getMap(YDOC_CHANGES_KEY).set('a', 'junk');
		expect(slideAuthor(like, first!)).toBeUndefined();
	});

	it('are found from the deck that was written to the room', () => {
		const slides = [slide('a')];
		const { doc } = room(slides);
		expect(roomsOfDeck(slides)).toContain(doc);
		expect(roomsOfDeck([slide('b')])).toStrictEqual([]);
	});
});
