import { createBackstagePresentation, NEW_WHILE_SHARED_TOAST, openPptxFile } from 'ooxml-ui/pptx';
import type { CompatibilityWarningToast } from 'ooxml-ui/pptx';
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
	getOverride: () => (() => void) | undefined,
	onPicked?: () => void,
): () => void {
	return () => {
		const override = getOverride();
		if (override) {
			override();
			return;
		}
		void (async () => {
			const picked = await openPptxFile();
			if (picked) {
				onPicked?.();
				await loader.load(picked.buffer);
			}
		})();
	};
}

/**
 * File > New: the last edits go to the old document's recovery copy, then its file, name and key
 * are let go (`startNew`), so no later Save or autosave reaches them.
 */
export function createNewPresentation(deps: {
	/** The host's own New (`onnewfile`), read at each command. */
	getOverride: () => ((templateId: string) => void) | undefined;
	editor: { setSlides(slides: PptxSlide[]): void };
	autosave: { releaseDocument(): void };
	startNew: () => void;
	/** In a shared session the new slides would replace everyone's, so New only says why not. */
	isShared: () => boolean;
	notify: (toast: CompatibilityWarningToast) => void;
}): (templateId: string) => void {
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
		deps.autosave.releaseDocument();
		deps.startNew();
		deps.editor.setSlides(createBackstagePresentation(templateId));
	};
}
