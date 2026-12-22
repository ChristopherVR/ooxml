import { cloneTemplateElementsBySlideId, historyTheme } from 'ooxml-ui/pptx';
import type { ProgressiveAssets, ProgressiveRewrite } from 'ooxml-ui/pptx';

import type { PresentationLoader } from '../state/presentation-loader.svelte';
import type { EditorSnapshot } from './editor-document-state';
import type { EditorState } from './editor-state.svelte';

/** The deck-wide parts of an undo snapshot as the finished load left them. */
function loadedParts(
	loader: PresentationLoader,
): Omit<EditorSnapshot, 'slides' | 'templateElementsBySlideId'> {
	return {
		slideMasters: loader.slideMasters,
		notesMaster: loader.notesMaster,
		handoutMaster: loader.handoutMaster,
		sections: loader.sections,
		headerFooter: loader.headerFooter,
		presentationProperties: loader.presentationProperties,
		customShows: loader.customShows,
		coreProperties: loader.coreProperties,
		appProperties: loader.appProperties,
		customProperties: loader.customProperties,
		tagCollections: loader.tagCollections,
		theme: historyTheme(loader.presentationTheme, loader.slideMasters),
	};
}

/**
 * Slides of a deck that opened early arrived: bring the edited slides and every undo and redo
 * state up to date. No undo step, and the dirty flag keeps what the user made of it. With `whole`
 * the load has finished, so the undo states also get the deck-wide parts it delivered; the live
 * ones are adopted by `useViewerEffects`.
 */
export function absorbArrivedSlides(
	editor: EditorState,
	loader: PresentationLoader,
	rewrite: ProgressiveRewrite,
	assets: ProgressiveAssets,
	whole: boolean,
): void {
	const parts = whole ? loadedParts(loader) : undefined;
	const copies = cloneTemplateElementsBySlideId(assets.templates);
	editor.history.controller.rewrite((snapshot) => ({
		...snapshot,
		...parts,
		slides: rewrite(snapshot.slides, true),
		templateElementsBySlideId: { ...snapshot.templateElementsBySlideId, ...copies },
	}));
	editor.slides = rewrite(editor.slides);
	editor.templateElementsBySlideId = {
		...editor.templateElementsBySlideId,
		...assets.templates,
	};
	// Tells autosave that this change of the slides is no edit.
	editor.seedNonce += 1;
}
