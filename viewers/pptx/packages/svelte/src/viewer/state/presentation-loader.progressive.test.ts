import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import {
	holdPresentationParse,
	longPresentation,
	LONG_DECK,
	slideTitles,
} from '../../../../shared/test-utils/progressive-load.mjs';
import { absorbArrivedSlides } from '../editor/editor-progressive';
import { EditorState } from '../editor/editor-state.svelte';
import { PresentationLoader } from './presentation-loader.svelte';

afterEach(() => vi.restoreAllMocks());

async function openLongDeck() {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const loader = new PresentationLoader();
	loader.getPreviewOptions = () => ({ getRoot: () => null, translate: (key) => key });
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => loader.handler,
		acceptSlides: (current, next) => loader.acceptSlides(current, next),
		whenDeckLoaded: () => loader.whenDeckLoaded(),
	});
	const incomplete = vi.fn();
	const partialLoad = vi.fn();
	loader.earlyOpen = {
		allowed: () => true,
		isBusy: () => false,
		isEdited: () => editor.dirty,
		copy: () => ({
			slides: editor.renderedSlides,
			settings: {
				sections: loader.sections,
				customShows: loader.customShows,
				presentationProperties: loader.presentationProperties,
				coreProperties: loader.coreProperties,
				appProperties: loader.appProperties,
				customProperties: loader.customProperties,
			},
		}),
		incomplete,
		partialLoad,
		abandoned: () => editor.setSlides([]),
		absorb: (rewrite, assets, whole) => absorbArrivedSlides(editor, loader, rewrite, assets, whole),
	};
	const loaded = loader.load(source);
	await held.entered;
	// What `useViewerEffects` does when `loadCount` goes up.
	expect(loader).toMatchObject({ loading: false, deckLoading: true, loadCount: 1 });
	editor.setSlides(loader.slides);
	return { held, loader, editor, loaded, incomplete, partialLoad };
}

it('keeps an edit and its undo state while the other slides arrive', async () => {
	const { held, loader, editor, loaded } = await openLongDeck();
	try {
		editor.pushHistory('Move');
		editor.slides = [editor.slides[1]!, editor.slides[0]!, ...editor.slides.slice(2)];
		editor.commitChange();
		expect(loader.whenDeckLoaded()).toBeDefined();
		held.release();
		await loaded;
		expect(loader).toMatchObject({ deckLoading: false, loadCount: 1, completeCount: 1 });
		expect(loader.whenDeckLoaded()).toBeUndefined();
		expect(slideTitles(editor.slides).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(slideTitles(editor.slides)).not.toContain(null);
		expect(editor.dirty).toBe(true);
		editor.undo();
		expect(slideTitles(editor.slides)).toEqual(
			Array.from({ length: LONG_DECK }, (_, index) => `Slide ${index + 1}`),
		);
	} finally {
		held.release();
		loader.dispose();
	}
}, 30_000);

it('empties an editor nobody has touched when the load fails', async () => {
	const { held, loader, editor, loaded, incomplete } = await openLongDeck();
	const save = editor.serialize().catch((error: unknown) => error);
	held.fail();
	await loaded;
	expect(await save).toBeInstanceOf(Error);
	expect(loader.error).toBeTruthy();
	expect(loader).toMatchObject({ deckLoading: false, slides: [] });
	expect(editor.slides).toEqual([]);
	expect(editor.canUndo).toBe(false);
	expect(incomplete).not.toHaveBeenCalled();
	loader.dispose();
}, 30_000);

it('keeps an edited deck when the load fails, and saves nothing', async () => {
	const { held, loader, editor, loaded, incomplete, partialLoad } = await openLongDeck();
	try {
		editor.pushHistory('Move');
		editor.slides = [editor.slides[1]!, editor.slides[0]!, ...editor.slides.slice(2)];
		editor.commitChange();
		const save = editor.serialize().catch((error: unknown) => error);
		held.fail();
		await loaded;
		expect(await save).toBeInstanceOf(Error);
		expect(incomplete).toHaveBeenCalledExactlyOnceWith(expect.stringMatching(/./u));
		expect(partialLoad.mock.calls).toEqual([['editable'], ['incomplete']]);
		expect(loader).toMatchObject({ error: null, deckLoading: true });
		expect(slideTitles(editor.slides).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(editor).toMatchObject({ dirty: true, canUndo: true });
		await expect(loader.whenDeckLoaded()).rejects.toThrow(/did not finish/u);
		await expect(editor.serialize()).rejects.toThrow(/did not finish/u);
		editor.undo();
		expect(slideTitles(editor.slides).slice(0, 2)).toEqual(['Slide 1', 'Slide 2']);
	} finally {
		loader.dispose();
	}
}, 30_000);

it('keeps what surrounds the slides as the user left it, and the masters in undo', async () => {
	const { held, loader, editor, loaded } = await openLongDeck();
	try {
		editor.pushHistory('Section');
		editor.sections = [{ id: 'mine', name: 'Mine', slideIds: [] }];
		editor.commitChange();
		const nonce = editor.seedNonce;
		held.release();
		await loaded;
		expect(editor.sections).toMatchObject([{ id: 'mine' }]);
		// The same deck: notes typed meanwhile and an open text editor stay.
		expect(editor.seedNonce).toBe(nonce);
		expect(editor.arrivalNonce).toBeGreaterThan(0);
		editor.undo();
		expect(editor.sections).toEqual([]);
		expect(editor.slideMasters).toHaveLength(loader.slideMasters.length);
	} finally {
		held.release();
		loader.dispose();
	}
}, 30_000);
