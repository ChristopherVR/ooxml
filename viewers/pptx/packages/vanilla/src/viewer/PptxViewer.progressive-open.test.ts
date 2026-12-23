// @vitest-environment happy-dom
import { PptxHandler } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import {
	holdPresentationParse,
	longPresentation,
	LONG_DECK,
	slideTitles,
} from '../../../shared/test-utils/progressive-load.mjs';
import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';
import type { PptxViewerOptions } from './types';

/** For the rest of a long deck, or a part that loads on first use, on a busy machine. */
const WAIT = { timeout: 15_000 };

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

function open(source: Uint8Array, options: Partial<PptxViewerOptions> = {}): PptxViewer {
	const host = document.createElement('div');
	document.body.append(host);
	return createPptxViewer(host, {
		editable: true,
		autosave: false,
		googleFonts: false,
		source,
		...options,
	}) as PptxViewer;
}

const titles = (viewer: PptxViewer) => slideTitles(viewer.store.get().slides);

it('edits a parsed slide while the rest parses, and saves the whole deck', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const onLoad = vi.fn();
	const onPartialLoad = vi.fn();
	const viewer = open(source, { onLoad, onPartialLoad });
	try {
		await held.entered;
		expect(viewer.store.get()).toMatchObject({ loading: false, deckLoading: true, dirty: false });
		expect(viewer.getSlideCount()).toBe(LONG_DECK);
		expect(onLoad).not.toHaveBeenCalled();
		expect(onPartialLoad.mock.calls).toEqual([['editable']]);
		const id = viewer.getElements(0).at(-1)!.id;
		viewer.updateElement(id, { x: 123 });
		viewer.moveSlide(0, 2);
		let bytes: Uint8Array | undefined;
		const saved = viewer.save().then((result) => (bytes = result));
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(bytes).toBeUndefined();

		held.release();
		await saved;
		expect(onLoad).toHaveBeenCalledOnce();
		expect(onPartialLoad).toHaveBeenCalledOnce();
		expect(viewer.store.get().deckLoading).toBe(false);
		expect(titles(viewer).slice(0, 4)).toEqual(['Slide 2', 'Slide 3', 'Slide 1', 'Slide 4']);
		expect(titles(viewer)).not.toContain(null);
		viewer.undo();
		viewer.undo();
		// The undo states were taken while slides were missing; they bring none of that back.
		expect(titles(viewer)).toEqual(
			Array.from({ length: LONG_DECK }, (_, index) => `Slide ${index + 1}`),
		);

		const reader = new PptxHandler();
		const written = await reader.load(Uint8Array.from(bytes!).buffer);
		expect(written.slides).toHaveLength(LONG_DECK);
		expect(written.slides[2]!.elements.at(-1)).toMatchObject({ text: 'Slide 1', x: 123 });
		reader.dispose();
	} finally {
		held.release();
		viewer.destroy();
	}
});

it.each([
	['a text box', () => Object.assign(document.createElement('div'), { id: 'inline' })],
	['a SmartArt node', () => document.createElement('textarea')],
])(
	'leaves the editor of %s open when the rest arrives, then updates the chrome',
	async (_what, create) => {
		const source = await longPresentation(PptxHandler);
		const held = holdPresentationParse(PptxHandler);
		const viewer = open(source);
		try {
			await held.entered;
			const rebuild = vi.spyOn(viewer as unknown as { rebuildChrome(): void }, 'rebuildChrome');
			const editor = create();
			if (editor.id === 'inline') {
				editor.dataset.inlineEditor = '';
			}
			viewer.container.append(editor);
			editor.focus();
			held.release();
			await vi.waitFor(() => expect(viewer.store.get().deckLoading).toBe(false), WAIT);
			await new Promise((resolve) => setTimeout(resolve, 200));
			expect(editor.isConnected).toBe(true);
			expect(rebuild).not.toHaveBeenCalled();
			editor.remove();
			await vi.waitFor(() => expect(rebuild).toHaveBeenCalledOnce(), WAIT);
		} finally {
			held.release();
			viewer.destroy();
		}
	},
);

it('keeps the place and the keyboard focus of the slide list when the rest arrives', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const viewer = open(source);
	const list = () => viewer.container.querySelector('[data-pptx-chrome="slide-list"]')!;
	try {
		await held.entered;
		const before = list();
		before.querySelector<HTMLElement>('[aria-current="true"]')!.focus();
		before.scrollTop = 900;
		held.release();
		await vi.waitFor(() => expect(before.isConnected).toBe(false), WAIT);
		expect(list().scrollTop).toBe(900);
		expect(list().contains(document.activeElement)).toBe(true);
		expect(document.activeElement?.getAttribute('aria-current')).toBe('true');
	} finally {
		held.release();
		viewer.destroy();
	}
});

it('refuses a command on a slide that has not parsed', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const viewer = open(source);
	try {
		await held.entered;
		const before = viewer.store.get().slides;
		viewer.duplicateSlides([LONG_DECK - 1]);
		viewer.toggleHideSlides([LONG_DECK - 1]);
		expect(viewer.store.get().slides).toBe(before);
		expect(viewer.canUndo()).toBe(false);
		// Redo survives a refused command.
		viewer.moveSlide(0, 2);
		viewer.undo();
		viewer.duplicateSlides([LONG_DECK - 1]);
		expect(viewer.canRedo()).toBe(true);
		expect(() => viewer.exportJson()).toThrow(/not finished loading/u);
	} finally {
		held.release();
		viewer.destroy();
	}
});

it('leaves no undo step for an insert or a slide setting on a slide that has not parsed', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const onNotesUpdate = vi.fn();
	const viewer = open(source, { onNotesUpdate });
	try {
		await held.entered;
		viewer.moveSlide(0, 2);
		viewer.undo();
		viewer.goToSlide(LONG_DECK - 1);
		const before = viewer.store.get().slides;
		const actions = viewer.editor.getEditActions();
		actions.insertElement({
			type: 'shape',
			id: 'refused',
			x: 0,
			y: 0,
			width: 10,
			height: 10,
		} as PptxElement);
		actions.setSlideBackgroundColor('#ff0000');
		actions.clearSlideBackground();
		actions.setHideBackgroundGraphics(true);
		actions.applyTransition('fade', 500, false);
		actions.applyTransitionChange({ advanceAfterMs: 1000 });
		viewer.editor.commitNotes('Nobody has seen this slide');
		viewer.editor.commitNotesShapes(LONG_DECK - 1, []);
		expect(viewer.store.get().slides).toBe(before);
		expect(viewer.store.get().selectedElementIds).not.toContain('refused');
		expect(onNotesUpdate).not.toHaveBeenCalled();
		expect(viewer.canUndo()).toBe(false);
		expect(viewer.canRedo()).toBe(true);
	} finally {
		held.release();
		viewer.destroy();
	}
});

it('keeps an edited deck when the load fails, and saves nothing', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const onError = vi.fn();
	const onPartialLoad = vi.fn();
	const viewer = open(source, { onError, onPartialLoad });
	try {
		await held.entered;
		viewer.moveSlide(0, 2);
		const save = viewer.save().catch((error: unknown) => error);
		held.fail();
		expect(await save).toBeInstanceOf(Error);
		await vi.waitFor(() => expect(onError).toHaveBeenCalled(), WAIT);
		expect(onPartialLoad.mock.calls).toEqual([['editable'], ['incomplete']]);
		// A host knows that the deck stays before it hears of the error.
		expect(onPartialLoad.mock.invocationCallOrder[1]).toBeLessThan(
			onError.mock.invocationCallOrder[0]!,
		);
		expect(viewer.store.get()).toMatchObject({ error: null, dirty: true, deckLoading: true });
		expect(titles(viewer).slice(0, 3)).toEqual(['Slide 2', 'Slide 3', 'Slide 1']);
		await expect(viewer.save()).rejects.toThrow(/did not finish/u);
		viewer.undo();
		expect(titles(viewer).slice(0, 3)).toEqual(['Slide 1', 'Slide 2', 'Slide 3']);
		expect(document.querySelector('[data-pptx-deck-incomplete] button')).not.toBeNull();
		expect(() => viewer.exportJson()).toThrow(/not finished loading/u);

		// File > New leaves the incomplete deck behind: what it opens can be saved.
		viewer.createPresentation('warm');
		document
			.querySelector('office-ui-message-dialog')!
			.shadowRoot!.querySelector<HTMLButtonElement>('button.confirm')!
			.click();
		await vi.waitFor(() => expect(viewer.store.get().deckLoading).toBe(false), WAIT);
		await vi.waitFor(() => expect(viewer.getSlideCount()).toBe(1), WAIT);
		expect(document.querySelector('[data-pptx-deck-incomplete]')).toBeNull();
		expect(viewer.canUndo()).toBe(false);
		expect((await viewer.save()).byteLength).toBeGreaterThan(0);
	} finally {
		viewer.destroy();
	}
});

it('keeps the sections and custom shows changed while the slides load', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const viewer = open(source);
	try {
		await held.entered;
		const customShows = [{ id: '7', name: 'Short', slideRIds: [] }];
		const sections = [{ id: 'mine', name: 'Mine', slideIds: [] }];
		viewer.store.set({ customShows, activeCustomShowId: '7', sections });
		held.release();
		await vi.waitFor(() => expect(viewer.store.get().deckLoading).toBe(false), WAIT);
		expect(viewer.store.get()).toMatchObject({ customShows, activeCustomShowId: '7', sections });
	} finally {
		held.release();
		viewer.destroy();
	}
});

it('leaves only the error when the load fails and nobody has touched the deck', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const onError = vi.fn();
	const viewer = open(source, { onError });
	try {
		await held.entered;
		const save = viewer.save().catch((error: unknown) => error);
		held.fail();
		expect(await save).toBeInstanceOf(Error);
		await vi.waitFor(() => expect(viewer.store.get().error).toBeTruthy(), WAIT);
		expect(viewer.store.get()).toMatchObject({ slides: [], dirty: false, deckLoading: false });
		expect(viewer.canUndo()).toBe(false);
	} finally {
		viewer.destroy();
	}
});

it('opens whole for a viewer that is told to join a room', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const viewer = open(source, {
		collaboration: { roomId: 'room', userName: 'Ada', serverUrl: 'ws://127.0.0.1:1' },
	});
	try {
		await held.entered;
		expect(viewer.store.get()).toMatchObject({ loading: true, deckLoading: false, slides: [] });
	} finally {
		held.release();
		viewer.destroy();
	}
});

it('opens a new presentation while a deck still loads, and drops that load', async () => {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler);
	const onError = vi.fn();
	const viewer = open(source, { onError });
	try {
		await held.entered;
		viewer.createPresentation('blank');
		await vi.waitFor(() => expect(viewer.getSlideCount()).toBe(1), WAIT);
		held.fail();
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(viewer.store.get()).toMatchObject({ error: null, deckLoading: false });
		expect(viewer.getSlideCount()).toBe(1);
		expect(onError).not.toHaveBeenCalled();
	} finally {
		viewer.destroy();
	}
});
