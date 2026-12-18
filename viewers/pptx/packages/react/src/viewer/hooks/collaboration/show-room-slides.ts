import type { PptxSlide } from 'pptx-viewer-core';
import type { Dispatch, SetStateAction } from 'react';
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
