/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import type { YjsFactories } from 'ooxml-ui/pptx';
import { observeYDocSlides, readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import { SlideSyncEngine } from './collaboration-slide-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const slide = (id: string, notes?: string): PptxSlide =>
	({ id, elements: [], ...(notes ? { notes } : {}) }) as unknown as PptxSlide;

it('keeps an edit made while disconnected when the room changed meanwhile', () => {
	const doc = new Y.Doc();
	const sync = new SlideSyncEngine();
	let shown: PptxSlide[] = [slide('s1'), slide('s2'), slide('s3')];
	sync.bind({
		ydoc: doc as never,
		factories,
		onRemoteSlides: (slides) => {
			shown = slides;
		},
		scheduleWriteBack: () => undefined,
	});
	observeYDocSlides(doc as never, (_events, transaction) => sync.onRemoteChange(transaction));
	sync.gate.open();
	sync.broadcast(shown);

	sync.gate.reset(); // the connection dropped
	shown = [slide('s1', 'mine'), slide('s2'), slide('s3')];
	sync.broadcast(shown);
	reconcileSlidesInYDoc([slide('s1'), slide('s2', 'theirs')], doc as never, factories, 'peer');
	sync.broadcast(shown); // the editor re-reports what it shows
	sync.gate.open();

	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(shown).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc as never)).toStrictEqual(expected);
	doc.destroy();
});

it('publishes an edit whose first write failed, and the changes after it', () => {
	const doc = new Y.Doc();
	const sync = new SlideSyncEngine();
	let shown: PptxSlide[] = [slide('s1'), slide('s2')];
	sync.bind({
		ydoc: doc as never,
		factories,
		getSlides: () => shown,
		onRemoteSlides: (slides) => {
			shown = slides;
		},
		scheduleWriteBack: () => undefined,
	});
	observeYDocSlides(doc as never, (_events, transaction) => sync.onRemoteChange(transaction));
	sync.gate.open();
	sync.broadcast(shown);
	shown = [slide('s1', 'mine'), slide('s2')];
	const { transact } = doc;
	doc.transact = () => {
		throw new Error('refused');
	};
	expect(() => sync.broadcast(shown)).toThrow('refused');
	doc.transact = transact;
	reconcileSlidesInYDoc([slide('s1'), slide('s2', 'theirs')], doc as never, factories, 'peer');
	sync.broadcast(shown);
	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(shown).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc as never)).toStrictEqual(expected);
	doc.destroy();
});
