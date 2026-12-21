/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import type { DeckStyleHandler, HeldDeck, YjsFactories } from 'ooxml-ui/pptx';
import {
	createDeckStyleHost,
	observeYDocSlides,
	readSlidesFromYDoc,
	reconcileSlidesInYDoc,
} from 'ooxml-ui/pptx';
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

const handler = {
	resolveStyleMatrixReferences: () => ({ shapeStyle: {} }),
	applyBackgroundStyleToSlides: (slides: PptxSlide[]) => ({
		slides: slides.map((item) => ({ ...item, backgroundColor: 'blue' })),
		templateElementsBySlideId: {},
	}),
};
const hover = { kind: 'backgroundStyle', styleIndex: 4, scope: 'all' } as const;
const filled = (backgroundColor: string, notes?: string): PptxSlide[] => [
	{ ...slide('s1', notes), backgroundColor },
];

it('keeps a collaborator from being reverted by a Design gallery preview of the same field', () => {
	const doc = new Y.Doc();
	const sync = new SlideSyncEngine();
	let shown = filled('red');
	let held: HeldDeck | undefined;
	const design = createDeckStyleHost(() => ({
		read: () => ({
			slides: shown,
			templateElementsBySlideId: {},
			theme: undefined,
			themeColorMap: undefined,
		}),
		show: (state) => {
			shown = state.slides;
		},
		hold: (_on, deck) => {
			held = deck;
		},
		handler: () => handler as unknown as DeckStyleHandler,
		selectedSlideIds: () => [],
		apply: () => undefined,
	}));
	sync.bind({
		ydoc: doc as never,
		factories,
		getSlides: () => held?.slides ?? shown,
		isPaused: () => held !== undefined,
		onRemoteSlides: (slides) => {
			if (held) {
				held.adopt({ slides });
			} else {
				shown = slides;
			}
		},
		scheduleWriteBack: () => undefined,
	});
	observeYDocSlides(doc as never, (_events, transaction) => sync.onRemoteChange(transaction));
	sync.gate.open();
	sync.broadcast(shown);

	sync.gate.reset(); // the connection dropped, with an edit not sent yet
	shown = [{ ...filled('red')[0]!, name: 'mine' } as PptxSlide];
	sync.broadcast(shown);
	design.preview(hover);
	reconcileSlidesInYDoc(filled('green', 'theirs'), doc as never, factories, 'peer');
	sync.broadcast(shown); // whatever reports the slides now reports the preview
	sync.gate.open();
	expect(shown[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs', name: 'mine' });
	expect(readSlidesFromYDoc(doc as never)[0]).toMatchObject(filled('green', 'theirs')[0]!);
	design.endPreview();
	sync.broadcast(shown); // the editor broadcasts when the preview ends
	const expected = [{ ...filled('green', 'theirs')[0]!, name: 'mine' }];
	expect(shown).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc as never)).toStrictEqual(expected);
	doc.destroy();
});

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
