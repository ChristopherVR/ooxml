import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';
import { effectScope, ref } from 'vue';

import {
	holdPresentationParse,
	longPresentation,
	LONG_DECK,
	slideTitles,
} from '../../../../shared/test-utils/progressive-load.mjs';
import type { HistorySnapshot } from './useEditorHistory';
import { useLoadContent } from './useLoadContent';

afterEach(() => vi.restoreAllMocks());

const notesMaster = { path: 'ppt/notesMasters/notesMaster1.xml' };

async function openLongDeck(edited = false) {
	const source = await longPresentation(PptxHandler);
	const held = holdPresentationParse(PptxHandler, undefined, (data) => ({ ...data, notesMaster }));
	const applied = vi.fn();
	const abandoned = vi.fn();
	const incomplete = vi.fn();
	const partialLoad = vi.fn();
	const shown = vi.fn();
	/** One undo state, taken while slides are missing. */
	const stored = { value: null as HistorySnapshot | null };
	const scope = effectScope();
	const loader = scope.run(() =>
		useLoadContent(ref(source), {
			preview: { getRoot: () => null, translate: (key) => key },
			onContentApplied: applied,
			onDeckShown: shown,
			earlyOpen: {
				allowed: () => true,
				isBusy: () => false,
				isEdited: () => edited,
				copyTo: () => ({}),
				incomplete,
				partialLoad,
				opened: vi.fn(),
				abandoned,
				rewriteHistory: (map) => {
					stored.value = stored.value && map(stored.value);
				},
			},
		}),
	)!;
	await held.entered;
	expect(loader.loading.value).toBe(false);
	expect(loader.deckLoading.value).toBe(true);
	return { held, scope, loader, applied, abandoned, incomplete, partialLoad, shown, stored };
}

it('keeps an edit and its undo state while the other slides arrive', async () => {
	const { held, scope, loader, applied, stored } = await openLongDeck();
	try {
		stored.value = { slides: [...loader.slides.value], template: {} };
		const [first, second, ...rest] = loader.slides.value;
		loader.slides.value = [second!, first!, ...rest];
		// A command that reaches a slide nobody has seen changes nothing.
		const before = loader.slides.value;
		loader.slides.value = before.map((slide) => ({ ...slide, hidden: true }));
		expect(loader.slides.value).toBe(before);
		expect(applied).not.toHaveBeenCalled();
		held.release();
		await loader.whenDeckLoaded();
		expect(applied).toHaveBeenCalledExactlyOnceWith(true);
		expect(slideTitles(loader.slides.value).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(slideTitles(loader.slides.value)).not.toContain(null);
		expect(slideTitles(stored.value!.slides)).toEqual(
			Array.from({ length: LONG_DECK }, (_, index) => `Slide ${index + 1}`),
		);
	} finally {
		held.release();
		scope.stop();
	}
}, 30_000);

it('empties a deck nobody has touched when the load fails', async () => {
	const { held, scope, loader, abandoned } = await openLongDeck();
	const waiting = loader.whenDeckLoaded()!.catch((error: unknown) => error);
	held.fail();
	expect(await waiting).toBeInstanceOf(Error);
	await vi.waitFor(() => expect(loader.error.value).toBeTruthy());
	expect(abandoned).toHaveBeenCalledOnce();
	expect(loader.slides.value).toEqual([]);
	expect(loader.deckLoading.value).toBe(false);
	scope.stop();
}, 30_000);

it('keeps an edited deck when the load fails, and stays closed to a save', async () => {
	const { held, scope, loader, abandoned, incomplete, partialLoad, stored } =
		await openLongDeck(true);
	try {
		stored.value = { slides: [...loader.slides.value], template: {} };
		const [first, second, ...rest] = loader.slides.value;
		loader.slides.value = [second!, first!, ...rest];
		const waiting = loader.whenDeckLoaded()!.catch((error: unknown) => error);
		held.fail();
		expect(await waiting).toBeInstanceOf(Error);
		await vi.waitFor(() => expect(incomplete).toHaveBeenCalledOnce());
		expect(partialLoad.mock.calls).toEqual([['editable'], ['incomplete']]);
		expect(abandoned).not.toHaveBeenCalled();
		expect(loader.error.value).toBeNull();
		expect(loader.deckLoading.value).toBe(true);
		expect(slideTitles(loader.slides.value).slice(0, 3)).toEqual(['Slide 2', 'Slide 1', 'Slide 3']);
		expect(slideTitles(stored.value!.slides).slice(0, 2)).toEqual(['Slide 1', 'Slide 2']);
		await expect(loader.whenDeckLoaded()).rejects.toThrow(/did not finish/u);
	} finally {
		scope.stop();
	}
}, 30_000);

it('keeps what the user changed around the slides, and gives undo the loaded masters', async () => {
	const { held, scope, loader, shown, stored } = await openLongDeck();
	try {
		stored.value = { slides: [...loader.slides.value], template: {} };
		loader.sections.value = [{ id: 'mine', name: 'Mine', slideIds: [] }];
		loader.customShows.value = [{ id: '7', name: 'Short', slideRIds: [] }];
		held.release();
		await loader.whenDeckLoaded();
		expect(loader.sections.value).toMatchObject([{ id: 'mine' }]);
		expect(loader.customShows.value).toMatchObject([{ id: '7' }]);
		expect(shown).toHaveBeenCalledOnce();
		expect(stored.value).toMatchObject({ notesMaster });
		expect(stored.value?.slideMasters).toHaveLength(loader.slideMasters.value.length);
	} finally {
		held.release();
		scope.stop();
	}
}, 30_000);
