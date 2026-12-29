// @vitest-environment happy-dom
import type { PptxSlide } from 'ooxml-core/pptx';
import {
	notePublishing,
	writeSlidesToYDoc,
	type YDocLike,
	type YjsFactories,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { registerSharedSlideRoom } from '../shared-slide-rooms';
import { createSlideChangesController } from './slide-changes-controller';

const factories: YjsFactories = {
	createMap: () => new Y.Map() as never,
	createArray: () => new Y.Array() as never,
	createText: () => new Y.Text() as never,
};
/** The first use loads code. */
const WAIT = { timeout: 10_000 };

const deck = (): PptxSlide[] =>
	['a', 'b', 'c'].map((id, index) => ({
		id,
		rId: id,
		slideNumber: index + 1,
		elements: [],
	}));

const cleanups: (() => void)[] = [];
afterEach(() => {
	for (const clean of cleanups.splice(0)) clean();
});

/** What a host's store keeps, as a device does from one visit to the next. */
function seenStore() {
	const codes = new Set<string>();
	return {
		codes,
		read: vi.fn(async (keys: readonly string[]) => keys.filter((key) => codes.has(key))),
		markRead: vi.fn(async (keys: readonly string[]) => keys.forEach((key) => codes.add(key))),
	};
}

/** A page in a room, with its own copy of the room's document. */
function join(
	store: ReturnType<typeof seenStore>,
	doc: Y.Doc,
	{ name = 'Ada', enabled = true, role = 'collaborator' } = {},
) {
	const slides = deck();
	writeOnce(slides, doc);
	let current = 0;
	const leave = registerSharedSlideRoom(doc, { roomId: 'room', userName: name, role });
	const controller = createSlideChangesController({
		slides: () => slides,
		currentSlide: () => current,
		viewing: () => true,
		settings: () => ({ state: { enabled, provider: store }, remember: true }),
	});
	controller.sync();
	cleanups.push(() => {
		controller.dispose();
		leave();
	});
	return {
		controller,
		slides,
		leave,
		show: (index: number) => {
			current = index;
			controller.sync();
		},
		changed: () => controller.getSnapshot()?.changed,
	};
}

/** Fills an empty room with the deck; with a room that has it, ties these slides to it. */
function writeOnce(slides: PptxSlide[], doc: Y.Doc): void {
	const like = doc as unknown as YDocLike;
	if (doc.getArray('pptx:slides').length === 0) writeSlidesToYDoc(slides, like, factories);
	else notePublishing(like, slides);
}

/** Somebody else changes a slide: it arrives as an update, as from a server. */
function changeElsewhere(doc: Y.Doc, index: number, value: string): void {
	const other = new Y.Doc();
	Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
	(other.getArray('pptx:slides').get(index) as Y.Map<unknown>).set('backgroundColor', value);
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(other, Y.encodeStateVector(doc)), 'remote');
}

const settled = (store: ReturnType<typeof seenStore>) =>
	vi.waitFor(() => expect(store.codes.size).toBeGreaterThan(3), WAIT);

describe('slides that others changed', () => {
	it('marks nothing of a room seen for the first time', async () => {
		const store = seenStore();
		const page = join(store, new Y.Doc());
		await settled(store);
		await vi.waitFor(() => expect(page.changed()).toStrictEqual([false, false, false]), WAIT);
	});

	it('marks a change from the room until its slide was shown for a second', async () => {
		const store = seenStore();
		const doc = new Y.Doc();
		const page = join(store, doc);
		await settled(store);
		changeElsewhere(doc, 1, '#000000');
		await vi.waitFor(() => expect(page.changed()).toStrictEqual([false, true, false]), WAIT);
		expect(page.controller.getSnapshot()?.entries).toMatchObject([
			{ id: 'b', index: 1, isNew: false, parts: ['settings'] },
		]);
		page.show(1);
		await vi.waitFor(() => expect(page.changed()).toStrictEqual([false, false, false]), WAIT);
	});

	it('marks none of this page’s own changes, and says who made them', async () => {
		const store = seenStore();
		const doc = new Y.Doc();
		join(store, doc, { name: 'Ada' });
		await settled(store);
		const before = store.codes.size;
		(doc.getArray('pptx:slides').get(2) as Y.Map<unknown>).set('hidden', true);
		await vi.waitFor(() => expect(store.codes.size).toBeGreaterThan(before), WAIT);
		await vi.waitFor(
			() => expect(doc.getMap('pptx:changes').get('c')).toMatchObject({ n: 'Ada' }),
			WAIT,
		);
	});

	it('says who made a change at once, while they may still write', async () => {
		const store = seenStore();
		const doc = new Y.Doc();
		const page = join(store, doc, { name: 'Ada' });
		await settled(store);
		await vi.waitFor(() => expect(page.changed()).toBeDefined(), WAIT);
		(doc.getArray('pptx:slides').get(2) as Y.Map<unknown>).set('hidden', true);
		expect(doc.getMap('pptx:changes').get('c')).toMatchObject({ n: 'Ada' });
		const written = vi.fn();
		doc.on('update', written);
		await vi.waitFor(() => expect(store.markRead.mock.calls.length).toBeGreaterThan(2), WAIT);
		expect(written).not.toHaveBeenCalled();
	});

	it('writes nothing later for a change made while it was still reading', async () => {
		const store = seenStore();
		let answer!: () => void;
		const held = new Promise<void>((resolve) => (answer = resolve));
		const read = store.read.getMockImplementation()!;
		store.read.mockImplementation(async (keys) => {
			await held;
			return read(keys);
		});
		const doc = new Y.Doc();
		join(store, doc, { name: 'Ada' });
		await vi.waitFor(() => expect(store.read).toHaveBeenCalled(), WAIT);
		(doc.getArray('pptx:slides').get(2) as Y.Map<unknown>).set('hidden', true);
		expect(doc.getMap('pptx:changes').get('c')).toMatchObject({ n: 'Ada' });
		const written = vi.fn();
		doc.on('update', written);
		answer();
		await vi.waitFor(() => expect(store.markRead.mock.calls.length).toBeGreaterThan(2), WAIT);
		expect(written).not.toHaveBeenCalled();
	});

	it('writes nothing into the room for a viewer of it', async () => {
		const store = seenStore();
		const doc = new Y.Doc();
		join(store, doc, { role: 'viewer' });
		await settled(store);
		const before = store.codes.size;
		(doc.getArray('pptx:slides').get(0) as Y.Map<unknown>).set('hidden', true);
		await vi.waitFor(() => expect(store.codes.size).toBeGreaterThan(before), WAIT);
		expect(doc.getMap('pptx:changes').size).toBe(0);
	});

	it('marks, on the next visit, what changed while away, and clears all at once', async () => {
		const store = seenStore();
		const doc = new Y.Doc();
		const first = join(store, doc);
		await settled(store);
		first.controller.dispose();
		first.leave();
		changeElsewhere(doc, 1, '#111111');
		changeElsewhere(doc, 2, '#222222');
		const again = join(store, doc);
		await vi.waitFor(() => expect(again.changed()).toStrictEqual([false, true, true]), WAIT);
		expect(again.controller.markAllRead()).toBe(true);
		expect(again.changed()).toStrictEqual([false, false, false]);
		expect(again.controller.markAllRead()).toBe(false);
	});

	it('does nothing when the host turned it off', async () => {
		const store = seenStore();
		const page = join(store, new Y.Doc(), { enabled: false });
		await new Promise((resolve) => setTimeout(resolve, 400));
		expect(store.read).not.toHaveBeenCalled();
		expect(page.changed()).toBeUndefined();
	});
});
