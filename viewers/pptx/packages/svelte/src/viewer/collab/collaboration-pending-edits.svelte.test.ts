/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import { readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, YjsFactories } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import type { CollaborationDeps } from './collaboration-deps';
import { CollaborationDocument } from './collaboration-document.svelte';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;
const slide = (id: string, notes?: string): PptxSlide =>
	({ id, elements: [], ...(notes ? { notes } : {}) }) as unknown as PptxSlide;

it('keeps an edit made while disconnected when the room changed meanwhile', () => {
	const doc = new Y.Doc();
	let slides = [slide('s1'), slide('s2'), slide('s3')];
	const room = new CollaborationDocument(
		{
			getSlides: () => slides,
			applyRemoteSlides: (next: PptxSlide[]) => {
				slides = next;
			},
		} as unknown as CollaborationDeps,
		() => {},
	);
	room.begin({ roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig);
	room.attach(doc, factories);
	room.gate.open();

	room.gate.reset(); // the connection dropped
	slides = [slide('s1', 'mine'), slide('s2'), slide('s3')];
	room.flush();
	reconcileSlidesInYDoc([slide('s1'), slide('s2', 'theirs')], doc, factories, 'peer');
	room.gate.open();

	const expected = [slide('s1', 'mine'), slide('s2', 'theirs')];
	expect(slides).toStrictEqual(expected);
	expect(readSlidesFromYDoc(doc)).toStrictEqual(expected);
	room.stop();
	doc.destroy();
});
