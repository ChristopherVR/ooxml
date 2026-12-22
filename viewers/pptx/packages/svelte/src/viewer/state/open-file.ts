import type { CompatibilityWarningToast, DeckReplacement, DocumentStorage } from 'ooxml-ui/pptx';
import { createBackstagePresentation, NEW_WHILE_SHARED_TOAST } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import type { PresentationLoader } from './presentation-loader.svelte';

/**
 * Build the File > Open > "Browse this device" handler.
 *
 * The host can override it (the `onopenfile` prop); otherwise this falls back
 * to the built-in native picker and loads the chosen deck in place. Without the
 * fallback the control is inert in every host that does not pass `onopenfile`,
 * which is what made it look dead in the demo; React, Vue, Angular and Vanilla
 * all fall back this way.
 *
 * `getOverride` is read lazily so a host that supplies the callback later (or
 * conditionally) still wins. `onPicked` runs once a deck was picked, before it
 * loads (the viewer drops a File > Open cloud file there).
 */
export function createOpenFile(
	loader: PresentationLoader,
	replacement: DeckReplacement,
	getOverride: () => (() => void) | undefined,
	onPicked?: () => void,
): () => void {
	return () => {
		const override = getOverride();
		if (override) {
			override();
			return;
		}
		void replacement.openDevice((buffer) => {
			onPicked?.();
			return loader.load(buffer);
		});
	};
}

/** File > Open > Recent, from the host's recovery store. */
export function createOpenRecentFile(
	loader: PresentationLoader,
	replacement: DeckReplacement,
	getStorage: () => DocumentStorage | undefined,
	onPicked: () => void,
): (key: string) => void {
	return (key) => {
		void replacement.openRecent(key, getStorage(), (bytes) => {
			onPicked();
			return loader.load(bytes);
		});
	};
}

export interface NewPresentationDeps {
	loader: PresentationLoader;
	replacement: DeckReplacement;
	/** The host's own New (`onnewfile`), read at each command. */
	getOverride: () => ((templateId: string) => void) | undefined;
	editor: { setSlides(slides: PptxSlide[]): void };
	/** Shows the first slide of the new presentation: `setSlides` tells the view nothing. */
	viewer: { setSlideCount(slideCount: number): void; first(): void };
	autosave: { releaseDocument(discard?: boolean): void };
	/** Protected View locks the slides, so they cannot be swapped. */
	isProtectedView: () => boolean;
	/** In a shared session the new slides would replace everyone's, so New only says why not. */
	isShared: () => boolean;
	notify: (toast: CompatibilityWarningToast) => void;
	/** Let go of the old document's file, name and key, so no later save reaches them. */
	startNew: () => void;
	/** Gets the bytes of a presentation that opens like a file, before they load. */
	onOpened: (bytes: Uint8Array) => void;
}

/**
 * File > New. It swaps the slides of the open deck, but while a deck loads, or after its load
 * failed, there is no package to keep, and Protected View locks its slides: then the new
 * presentation opens like a file.
 */
export function createNewPresentation(deps: NewPresentationDeps): (templateId: string) => void {
	const { loader, replacement, editor, viewer, autosave, isProtectedView, startNew, onOpened } =
		deps;
	return (templateId) => {
		const override = deps.getOverride();
		if (override) {
			override(templateId);
			return;
		}
		if (deps.isShared()) {
			deps.notify(NEW_WHILE_SHARED_TOAST);
			return;
		}
		void replacement.create({
			templateId,
			opensAsFile: () => loader.deckLoading || isProtectedView(),
			// `setSlides` starts a new undo history.
			undoable: false,
			swap: () => {
				// The last edits go to the old document's recovery copy before its key goes.
				autosave.releaseDocument();
				startNew();
				const slides = createBackstagePresentation(templateId);
				editor.setSlides(slides);
				viewer.setSlideCount(slides.length);
				viewer.first();
			},
			load: (bytes) => {
				autosave.releaseDocument(true);
				startNew();
				onOpened(bytes);
				return loader.load(bytes);
			},
		});
	};
}
