import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxSlide } from '../../index';
import { createRoomBaseline } from './collaboration-baseline';
import { applyLivePatch } from './collaboration-live-patch-target';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import { readSlidesFromYDoc } from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const slide = (id: string, notes = '', elements: unknown[] = []) =>
	({ id, notes, elements }) as unknown as PptxSlide;
const box = (text: string) => ({
	id: 'box',
	type: 'text',
	text,
	textSegments: [{ text, style: {} }],
});
const textOf = (slides: readonly PptxSlide[]) =>
	(slides[0]!.elements[0] as unknown as { text: string }).text;

describe('createRoomBaseline', () => {
	it('takes the room alone before anything was shared, and keeps local edits after', () => {
		const baseline = createRoomBaseline();
		const room = [slide('a', 'theirs')];
		expect(baseline.adopt(room)([slide('a', 'mine')])).toBe(room);
		const next = [slide('a', 'theirs'), slide('b')];
		expect(baseline.adopt(next)([slide('a', 'mine')])).toStrictEqual([
			slide('a', 'mine'),
			slide('b'),
		]);
		expect(baseline.adopt([slide('b')])(next)).toStrictEqual([slide('b')]);
	});

	it('does not take a deck that was never in the room for a shared one', () => {
		const baseline = createRoomBaseline();
		const placeholder = [slide('boot')];
		baseline.take(placeholder, false);
		expect(baseline.publish(placeholder, () => expect.unreachable())).toBe(false);
		const room = [slide('a')];
		expect(baseline.adopt(room)([slide('boot', 'x')])).toBe(room);
	});

	it('publishes everything again after a write that failed', () => {
		const baseline = createRoomBaseline();
		baseline.take([slide('a'), slide('b')]);
		const local = [slide('a', 'mine'), slide('b')];
		const fail = () => {
			throw new Error('no connection');
		};
		expect(() => baseline.publish(local, fail)).toThrow('no connection');
		// The edit still counts as this person's when the room changes before the next try.
		const merged = baseline.adopt([slide('a'), slide('b', 'theirs')])(local);
		expect(merged).toStrictEqual([slide('a', 'mine'), slide('b', 'theirs')]);
		let written = 0;
		expect(baseline.publish(merged, () => (written += 1))).toBe(true);
		expect(baseline.publish(merged, () => (written += 1))).toBe(false);
		expect(written).toBe(1);
	});

	it('never publishes a deck the last room change could not be merged into', () => {
		const baseline = createRoomBaseline();
		baseline.take([slide('a')]);
		const unreadable = slide('a');
		(unreadable as unknown as { loop: unknown }).loop = unreadable;
		expect(() => baseline.adopt([unreadable])).toThrow();
		expect(baseline.publish([slide('a', 'stale')], () => expect.unreachable())).toBe(false);
		const merged = baseline.adopt([slide('a', 'theirs')])([slide('a')]);
		expect(baseline.publish([...merged, slide('b')], () => {})).toBe(true);
	});

	it('counts text an open editor has already written once, beside the same letters of others', () => {
		const doc = new Y.Doc();
		const room = doc as unknown as YDocLike;
		reconcileSlidesInYDoc([slide('a', '', [box('Hi')])], room, factories);
		const baseline = createRoomBaseline();
		const shown = readSlidesFromYDoc(room);
		baseline.take(shown);
		const type = (value: string) =>
			applyLivePatch(
				room,
				factories,
				{ slideId: 'a', elementId: 'box', text: { value, source: {} } },
				1000,
			);
		type('Hi a');
		// A collaborator adds "cat" while the editor is open: its slides do not have "a" yet.
		const body = () => {
			const slides = doc.getArray<Y.Map<unknown>>('pptx:slides');
			const elements = slides.get(0).get('elements') as Y.Array<Y.Map<unknown>>;
			return elements.get(0).get('textBody') as Y.Text;
		};
		body().insert(4, 'cat');
		const open = baseline.adopt(readSlidesFromYDoc(room))(shown);
		expect(textOf(open)).toBe('Hi acat');
		type('Hi acat!');
		body().insert(0, '!');
		const committed = [slide('a', '', [box('Hi acat!')])];
		expect(textOf(baseline.adopt(readSlidesFromYDoc(room))(committed))).toBe('!Hi acat!');
		doc.destroy();
	});
});
