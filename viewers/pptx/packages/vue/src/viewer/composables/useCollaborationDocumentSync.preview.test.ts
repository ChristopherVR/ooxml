/** A collaborator edits what a Design gallery hover preview changes on this screen. */
import type { CollaborationConfig, HeldDeck, YDocLike, YjsFactories } from 'ooxml-ui/pptx';
import { readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';
import { effectScope, nextTick, ref, shallowRef } from 'vue';
import * as Y from 'yjs';

import { useCollaborationDocumentSync } from './useCollaborationDocumentSync';
import { useDeckStyleHost } from './useDeckStyleHost';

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

it('keeps a collaborator from being reverted by a Design gallery preview of the same field', async () => {
	const doc = new Y.Doc();
	const room = (): PptxSlide[] => readSlidesFromYDoc(doc as unknown as YDocLike);
	const slides = ref(filled('red'));
	const held = ref(false);
	const heldDeck = shallowRef<HeldDeck | undefined>(undefined);
	const scope = effectScope();
	const { design, sync } = scope.run(() => ({
		design: useDeckStyleHost({
			slides,
			templateElementsBySlideId: shallowRef({}),
			pptxTheme: ref(undefined),
			themeColorMap: ref(undefined),
			handler: shallowRef(handler as never),
			selectedSlideIds: () => [],
			pushHistory: () => {},
			held,
			heldDeck,
		}),
		sync: useCollaborationDocumentSync(
			{
				slides,
				slidesPaused: () => held.value,
				getHeldDeck: () => heldDeck.value,
				onRemoteSlides: (next) => {
					if (heldDeck.value) {
						heldDeck.value.adopt({ slides: next });
					} else {
						slides.value = next;
					}
				},
			},
			{ value: 'connected' },
		),
	}))!;
	sync.begin({ roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig);
	sync.attach(doc as unknown as YDocLike, factories);
	sync.gate.open();

	design.preview(hover);
	expect(slides.value[0]!.backgroundColor).toBe('blue');
	reconcileSlidesInYDoc(filled('green', 'theirs'), doc as unknown as YDocLike, factories, 'peer');
	sync.gate.reset();
	sync.gate.open();
	await nextTick();
	expect(slides.value[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs' });
	expect(room()).toMatchObject(filled('green', 'theirs'));
	design.endPreview();
	await nextTick();
	expect(slides.value).toMatchObject(filled('green', 'theirs'));
	expect(room()).toMatchObject(filled('green', 'theirs'));
	scope.stop();
	sync.dispose();
	doc.destroy();
});
