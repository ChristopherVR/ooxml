import { Injector } from '@angular/core';
import { PptxHandler } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import {
	holdPresentationParse,
	longPresentation,
	LONG_DECK,
	slideTitles,
} from '../../../shared/test-utils/progressive-load.mjs';
import { EditorStateService } from './editor-state.service';
import { LoadContentService } from './load-content.service';

afterEach(() => vi.restoreAllMocks());

async function openLongDeck() {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const injector = Injector.create({
		providers: [
			{ provide: LoadContentService, useClass: LoadContentService },
			{ provide: EditorStateService, useClass: EditorStateService },
		],
	});
	const loader = injector.get(LoadContentService);
	const editor = injector.get(EditorStateService);
	const incomplete = vi.fn();
	const partialLoad = vi.fn();
	loader.bindEarlyOpen({
		allowed: () => true,
		isBusy: () => false,
		isEdited: () => editor.dirty(),
		copy: () => ({
			slides: editor.slides(),
			settings: {
				sections: [...editor.sections()],
				customShows: loader.customShows(),
				presentationProperties: loader.presentationProperties(),
				coreProperties: loader.coreProperties(),
				appProperties: loader.appProperties(),
				customProperties: loader.customProperties(),
			},
		}),
		incomplete,
		partialLoad,
		opened: () => editor.setSlides(loader.slides(), loader.sections()),
		abandoned: () => editor.setSlides([]),
		absorb: (rewrite, assets, whole) => editor.absorbArrival(rewrite, assets, whole),
	});
	const loaded = loader.load(source, { getRoot: () => null, translate: (key) => key });
	await held.entered;
	expect(loader.loading()).toBe(false);
	expect(loader.deckLoading()).toBe(true);
	return { held, injector, loader, editor, loaded, incomplete, partialLoad };
}

it('keeps an edit and its undo state while the other slides arrive', async () => {
	const { held, injector, loader, editor, loaded } = await openLongDeck();
	try {
		editor.moveSlide(0, 1);
		const before = editor.slides();
		// A command that reaches a slide nobody has seen changes nothing and is no undo step.
		editor.applyReplacement(before.map((slide) => ({ ...slide, hidden: true })));
		expect(editor.slides()).toBe(before);
		editor.undo();
		const undone = editor.slides();
		editor.duplicateSlide(LONG_DECK - 1);
		editor.updateSlide(LONG_DECK - 1, { hidden: true });
		const shape = { type: 'shape', id: 'x', x: 0, y: 0, width: 9, height: 9 } as PptxElement;
		expect(editor.addElement(LONG_DECK - 1, shape)).toBeUndefined();
		expect(editor.selectedIds()).toEqual([]);
		expect(editor.slides()).toBe(undone);
		expect(editor.canRedo()).toBe(true);
		expect(editor.canUndo()).toBe(false);
		editor.redo();
		const revision = editor.editRevision();
		held.release();
		await loaded;
		expect(loader.deckLoading()).toBe(false);
		expect(slideTitles(editor.slides()).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(slideTitles(editor.slides())).not.toContain(null);
		// The deck as loaded, which a read-only viewer shows, is whole too.
		expect(slideTitles(loader.slides())).not.toContain(null);
		expect(editor.dirty()).toBe(true);
		expect(editor.editRevision()).toBe(revision);
		editor.undo();
		expect(slideTitles(editor.slides())).toEqual(
			Array.from({ length: LONG_DECK }, (_, index) => `Slide ${index + 1}`),
		);
		expect(editor.canUndo()).toBe(false);
	} finally {
		held.release();
		injector.destroy();
	}
}, 30_000);

it('empties an editor nobody has touched when the load fails', async () => {
	const { held, injector, loader, editor, loaded, incomplete } = await openLongDeck();
	const save = loader.getContent().catch((error: unknown) => error);
	held.fail();
	await loaded;
	expect(await save).toBeInstanceOf(Error);
	expect(loader.error()).toBeTruthy();
	expect(editor.slides()).toEqual([]);
	expect(editor.dirty()).toBe(false);
	expect(editor.canUndo()).toBe(false);
	expect(incomplete).not.toHaveBeenCalled();
	injector.destroy();
}, 30_000);

it('keeps an edited deck when the load fails, and saves nothing', async () => {
	const { held, injector, loader, editor, loaded, incomplete, partialLoad } = await openLongDeck();
	try {
		editor.moveSlide(0, 1);
		const save = loader.getContent().catch((error: unknown) => error);
		held.fail();
		await loaded;
		expect(await save).toBeInstanceOf(Error);
		expect(incomplete).toHaveBeenCalledOnce();
		expect(partialLoad.mock.calls).toEqual([['editable'], ['incomplete']]);
		expect(loader.error()).toBeNull();
		expect(loader.deckLoading()).toBe(true);
		expect(slideTitles(editor.slides()).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(editor.dirty()).toBe(true);
		await expect(loader.getContent()).rejects.toThrow(/did not finish/u);
		editor.undo();
		expect(slideTitles(editor.slides()).slice(0, 2)).toEqual(['Slide 1', 'Slide 2']);
	} finally {
		injector.destroy();
	}
}, 30_000);

it('keeps the sections and custom shows changed while the slides load', async () => {
	const { held, injector, loader, editor, loaded } = await openLongDeck();
	try {
		editor.sections.set([{ id: 'mine', name: 'Mine', slideIds: [] }]);
		loader.customShows.set([{ id: '7', name: 'Short', slideRIds: [] }]);
		held.release();
		await loaded;
		expect(editor.sections()).toMatchObject([{ id: 'mine' }]);
		expect(loader.customShows()).toMatchObject([{ id: '7' }]);
	} finally {
		held.release();
		injector.destroy();
	}
}, 30_000);
