import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import {
	createRoomBaseline,
	LOCAL_SYNC_ORIGIN,
	reconcileSlidesInYDoc,
} from './collaboration-reconcile';
import {
	createCollaborationSlidePublisher,
	readCollaborationSlidesForSave,
} from './collaboration-slide-publisher';
import {
	configureCollaborationMedia,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
	YDOC_MEDIA_KEY,
	YDOC_SLIDES_KEY,
} from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};
const original = 'https://example.test/old.png';
const replacement = 'data:image/png;base64,AQID';
const slides = (imageData: string, title?: string): PptxSlide[] => [
	{
		id: 'slide',
		rId: 'r',
		slideNumber: 1,
		notes: title,
		elements: [{ id: 'picture', type: 'picture', x: 0, y: 0, width: 10, height: 10, imageData }],
	},
];

function setup() {
	const doc = new Y.Doc();
	let finish!: (reference: string | undefined) => void;
	const storeMedia = vi.fn(
		() =>
			new Promise<string | undefined>((resolve) => {
				finish = resolve;
			}),
	);
	configureCollaborationMedia(doc, { storage: 'host-only', storeMedia });
	writeSlidesToYDoc(slides(original), doc, factories);
	const onError = vi.fn();
	const onCommitted = vi.fn();
	const baseline = createRoomBaseline();
	baseline.take(readSlidesFromYDoc(doc));
	const writer = createCollaborationSlidePublisher(doc, factories, onError, undefined, baseline);
	return {
		doc,
		baseline,
		storeMedia,
		writer,
		onError,
		onCommitted,
		publish: (isCurrent = () => true, title?: string) =>
			writer.publish({ slides: slides(replacement, title), isCurrent, onCommitted }),
		finish: (reference: string | undefined) => finish(reference),
		close() {
			writer.cancel();
			doc.destroy();
		},
	};
}

afterEach(() => {
	vi.useRealTimers();
});

describe('host-only viewer slide publisher', () => {
	it('rejects a pending or failed export and publishes in one update after a retry', async () => {
		const state = setup();
		const { doc, storeMedia, onCommitted, onError } = state;
		const update = vi.fn();
		const peer = new Y.Doc();
		let releaseRead!: (file: Uint8Array) => void;
		const loadMedia = vi.fn(
			() =>
				new Promise<Uint8Array>((resolve) => {
					releaseRead = resolve;
				}),
		);
		configureCollaborationMedia(peer, { storage: 'host-only', loadMedia, preferDataUrls: true });
		onCommitted.mockImplementation(() => {
			readCollaborationSlidesForSave(doc);
		});
		doc.on('update', update);
		try {
			state.publish();
			expect(() => readCollaborationSlidesForSave(doc)).toThrow('not been shared');
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledOnce());
			state.finish(undefined);
			await vi.waitFor(() => expect(onError).toHaveBeenCalledOnce());
			expect(() => readCollaborationSlidesForSave(doc)).toThrow('not been shared');
			expect(update).not.toHaveBeenCalled();
			expect(state.baseline.matches(readSlidesFromYDoc(doc))).toBe(true);
			expect(readSlidesFromYDoc(doc)[0].elements[0]).toMatchObject({ imageData: original });
			state.publish();
			await vi.waitFor(() => expect(storeMedia).toHaveBeenCalledTimes(2));
			state.finish('stored-picture');
			await vi.waitFor(() => expect(onCommitted).toHaveBeenCalledOnce());
			expect(state.baseline.matches(slides(replacement))).toBe(true);
			expect(() => readCollaborationSlidesForSave(doc)).not.toThrow();
			expect(update).toHaveBeenCalledOnce();
			expect(doc.getArray(YDOC_SLIDES_KEY).toJSON()[0].elements[0].imageData).toMatch(
				/^ooxml-media:/u,
			);
			expect([...doc.getMap(YDOC_MEDIA_KEY).values()]).toEqual([
				{ t: 'image/png', r: 'stored-picture', n: 3 },
			]);
			expect(onError).toHaveBeenCalledOnce();
			Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
			expect(() => readCollaborationSlidesForSave(peer)).toThrow();
			await vi.waitFor(() => expect(loadMedia).toHaveBeenCalledOnce());
			releaseRead(new Uint8Array([1, 2, 3]));
			await vi.waitFor(() =>
				expect(readCollaborationSlidesForSave(peer)[0].elements[0]).toMatchObject({
					imageData: replacement,
				}),
			);
		} finally {
			peer.destroy();
			state.close();
		}
	});

	it('does not publish the upload or overwrite a concurrent peer edit', async () => {
		const state = setup();
		const peer = new Y.Doc();
		try {
			Y.applyUpdate(peer, Y.encodeStateAsUpdate(state.doc));
			state.publish();
			await vi.waitFor(() => expect(state.storeMedia).toHaveBeenCalledOnce());
			(peer.getArray(YDOC_SLIDES_KEY).get(0) as Y.Map<unknown>).set(
				'notes',
				'Peer updated the notes',
			);
			Y.applyUpdate(state.doc, Y.encodeStateAsUpdate(peer));
			state.finish('unused-picture');
			await new Promise<void>((resolve) => setTimeout(resolve, 0));
			expect(state.onCommitted).not.toHaveBeenCalled();
			expect(state.onError).not.toHaveBeenCalled();
			const [shared] = readSlidesFromYDoc(state.doc);
			expect(shared.notes).toBe('Peer updated the notes');
			expect(shared.elements[0]).toMatchObject({ imageData: original });
			expect(state.doc.getMap(YDOC_MEDIA_KEY).size).toBe(0);
		} finally {
			peer.destroy();
			state.close();
		}
	});

	it('publishes an edit merged into a room change with the upload already made', async () => {
		const state = setup();
		const { doc, baseline, writer } = state;
		try {
			state.publish();
			await vi.waitFor(() => expect(state.storeMedia).toHaveBeenCalledOnce());
			reconcileSlidesInYDoc(slides(original, 'theirs'), doc, factories, 'peer');
			baseline.adopt(readSlidesFromYDoc(doc));
			writer.roomAdopted(true);
			expect(() => readCollaborationSlidesForSave(doc)).toThrow('not been shared');
			state.publish(undefined, 'theirs');
			state.finish('stored-picture');
			await vi.waitFor(() => expect(state.onCommitted).toHaveBeenCalledOnce());
			expect(state.storeMedia).toHaveBeenCalledOnce();
			expect([...doc.getMap(YDOC_MEDIA_KEY).values()]).toMatchObject([{ r: 'stored-picture' }]);
			expect(() => readCollaborationSlidesForSave(doc)).not.toThrow();
		} finally {
			state.close();
		}
	});

	it('takes the room as shared once it was adopted without edits of its own', async () => {
		const state = setup();
		try {
			state.publish();
			await vi.waitFor(() => expect(state.storeMedia).toHaveBeenCalledOnce());
			state.writer.roomAdopted(false);
			expect(() => readCollaborationSlidesForSave(state.doc)).not.toThrow();
			state.finish('unused-picture');
			await new Promise<void>((resolve) => setTimeout(resolve, 0));
			expect(state.onCommitted).not.toHaveBeenCalled();
		} finally {
			state.close();
		}
	});

	it('does not start a failed upload again with every change of a busy room', async () => {
		vi.useFakeTimers();
		const state = setup();
		const settled = () => vi.advanceTimersByTimeAsync(0);
		try {
			state.publish();
			await settled();
			state.finish(undefined);
			await settled();
			expect(state.onError).toHaveBeenCalledOnce();
			for (const title of ['a', 'ab', 'abc']) {
				state.writer.roomAdopted(true);
				state.publish(undefined, title);
				await vi.advanceTimersByTimeAsync(100);
			}
			expect(state.storeMedia).toHaveBeenCalledOnce();
			await vi.advanceTimersByTimeAsync(5000);
			expect(state.storeMedia).toHaveBeenCalledTimes(2);
			state.finish('stored-picture');
			await settled();
			expect(state.onCommitted).toHaveBeenCalledOnce();
			expect(readSlidesFromYDoc(state.doc)[0].notes).toBe('abc');
		} finally {
			state.close();
		}
	});

	it('tries again after a drag or text edit of this page that was given up', async () => {
		vi.useFakeTimers();
		const state = setup();
		const settled = () => vi.advanceTimersByTimeAsync(0);
		const move = (x: number) =>
			state.doc.transact(() => {
				const slide = state.doc.getArray(YDOC_SLIDES_KEY).get(0) as Y.Map<unknown>;
				(slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0).set('x', x);
			}, LOCAL_SYNC_ORIGIN);
		try {
			state.publish();
			await settled();
			move(5);
			move(0);
			state.finish('stored-picture');
			await settled();
			expect(state.onCommitted).not.toHaveBeenCalled();
			await vi.advanceTimersByTimeAsync(500);
			expect(state.onCommitted).toHaveBeenCalledOnce();
			expect(state.storeMedia).toHaveBeenCalledOnce();
		} finally {
			state.close();
		}
	});

	it('does not publish when readiness is revoked while the upload is pending', async () => {
		const state = setup();
		let ready = true;
		try {
			state.publish(() => ready);
			await vi.waitFor(() => expect(state.storeMedia).toHaveBeenCalledOnce());
			ready = false;
			state.finish('unused-picture');
			await new Promise<void>((resolve) => setTimeout(resolve, 0));
			expect(() => readCollaborationSlidesForSave(state.doc)).toThrow('not been shared');
			expect(state.onCommitted).not.toHaveBeenCalled();
			expect(readSlidesFromYDoc(state.doc)[0].elements[0]).toMatchObject({ imageData: original });
		} finally {
			state.close();
		}
	});
});
