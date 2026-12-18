/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import { observeYDocSlides, readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, YjsFactories } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import { createInitialViewerState, createStore } from '../state';
import { createSlidesSync } from './collaboration-slides-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const slide = (id: string, notes?: string): PptxSlide =>
	({ id, elements: [], ...(notes ? { notes } : {}) }) as unknown as PptxSlide;

it('keeps an edit made while disconnected when the room changed meanwhile', () => {
	const doc = new Y.Doc();
	const config = { roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig;
	const store = createStore(createInitialViewerState());
	store.set({ slides: [slide('s1'), slide('s2'), slide('s3')] });
	let kept = 0;
	const sync = createSlidesSync(
		store,
		() => {},
		() => (kept += 1),
	);
	const flush = () => sync.flushLocalSlides(doc, factories, config, false);
	flush();
	observeYDocSlides(doc, (_events, transaction) => {
		if (transaction?.origin === 'peer') {
			sync.applyRemoteSlides(doc, config, true);
		}
	});

	store.set({ slides: [slide('s1', 'mine'), slide('s2'), slide('s3')] });
	reconcileSlidesInYDoc([slide('s1'), slide('s2', 'theirs')], doc, factories, 'peer');
	expect(kept).toBe(1);
	flush();

	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(store.get().slides).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc)).toStrictEqual(expected);

	// Nothing of this person's is waiting: the room's slides are taken as they are.
	reconcileSlidesInYDoc([slide('s2')], doc, factories, 'peer');
	expect(kept).toBe(1);
	expect(store.get().slides).toStrictEqual([slide('s2')]);
	doc.destroy();
});
