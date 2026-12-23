import type { HeldDeck } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { useCallback } from 'react';
import type { Dispatch, RefObject, SetStateAction } from 'react';
import { flushSync } from 'react-dom';

/**
 * Show the room's slides after a collaborator's change, with the edits this editor has not
 * published yet (`merge`, from `RoomBaseline.adopt`).
 *
 * The updater sees edits that are queued but not rendered. The render is synchronous, so a click
 * right after the change runs a handler that knows the new slides: one from the render before would
 * compute its edit from the old slides and revert the collaborator.
 */
export function showRoomSlides(
	setSlides: Dispatch<SetStateAction<PptxSlide[]>>,
	merge: (shown: readonly PptxSlide[]) => PptxSlide[],
): void {
	flushSync(() => setSlides(merge));
}

/**
 * `setSlides` for what comes from the room: while a Design gallery preview shows, the room changes
 * the real deck behind it, never the previewed slides.
 */
export function useRoomSlidesSetter(
	setSlides: Dispatch<SetStateAction<PptxSlide[]>>,
	heldDeckRef: RefObject<HeldDeck | undefined>,
): Dispatch<SetStateAction<PptxSlide[]>> {
	return useCallback(
		(action) => {
			const held = heldDeckRef.current;
			if (held) {
				held.adopt({ slides: typeof action === 'function' ? action(held.slides) : action });
			} else {
				setSlides(action);
			}
		},
		[setSlides, heldDeckRef],
	);
}

type TemplateMap = Record<string, PptxElement[]>;

/** The same for the layout and master shapes kept per slide, which `useRoomLayoutArtwork` updates. */
export function useRoomTemplateSetter(
	setTemplateElements: Dispatch<SetStateAction<TemplateMap>>,
	heldDeckRef: RefObject<HeldDeck | undefined>,
): (update: (map: TemplateMap) => TemplateMap) => void {
	return useCallback(
		(update) => {
			const held = heldDeckRef.current;
			if (held) {
				held.adopt({ templateElementsBySlideId: update(held.templateElementsBySlideId) });
			} else {
				setTemplateElements(update);
			}
		},
		[setTemplateElements, heldDeckRef],
	);
}
