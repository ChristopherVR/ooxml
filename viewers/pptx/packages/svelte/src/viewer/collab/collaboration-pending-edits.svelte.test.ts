/** Edits this person made that had not reached the room when a collaborator's change arrived. */
import { readSlidesFromYDoc, reconcileSlidesInYDoc } from 'ooxml-ui/pptx';
import type { CollaborationConfig, YjsFactories } from 'ooxml-ui/pptx';
import type { PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { expect, it } from 'vitest';
import * as Y from 'yjs';

import { createEditorDeckStyleHost } from '../editor/editor-deck-style';
import { EditorState } from '../editor/editor-state.svelte';
import type { CollaborationDeps } from './collaboration-deps';
import { CollaborationDocument } from './collaboration-document.svelte';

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
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => handler as unknown as PptxHandler,
	});
	editor.editable = true;
	editor.setSlides(filled('red'));
	const room = new CollaborationDocument(
		{
			getSlides: () => editor.committedRenderedSlides,
			applyRemoteSlides: (next: PptxSlide[]) => editor.applyRemoteSlides(next),
		} as unknown as CollaborationDeps,
		() => {},
	);
	room.begin({ roomId: 'r', serverUrl: '', userName: 'A' } as CollaborationConfig);
	room.attach(doc, factories);
	room.gate.open();
	room.flush();

	const design = createEditorDeckStyleHost(editor);
	design.preview(hover);
	expect(editor.slides[0]!.backgroundColor).toBe('blue');
	reconcileSlidesInYDoc(filled('green', 'theirs'), doc, factories, 'peer');
	// The effect that publishes also runs while the preview shows, and when the gate opens.
	room.gate.reset();
	room.gate.open();
	expect(editor.slides[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs' });
	expect(readSlidesFromYDoc(doc)).toMatchObject(filled('green', 'theirs'));
	design.endPreview();
	room.flush();
	expect(editor.slides).toMatchObject(filled('green', 'theirs'));
	expect(readSlidesFromYDoc(doc)).toMatchObject(filled('green', 'theirs'));
	room.stop();
	doc.destroy();
});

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
