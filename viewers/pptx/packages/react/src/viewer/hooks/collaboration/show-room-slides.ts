import { adoptRoomSlides } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import type { Dispatch, SetStateAction } from 'react';
import { flushSync } from 'react-dom';

/**
 * Show the room's slides after a collaborator's change, with the edits this editor has not
 * published yet. `lastShared` is the echo baseline from before the change.
 *
 * The updater sees edits that are queued but not rendered. The render is synchronous, so a click
 * right after the change runs a handler that knows the new slides: one from the render before would
 * compute its edit from the old slides and revert the collaborator.
 */
export function showRoomSlides(
	setSlides: Dispatch<SetStateAction<PptxSlide[]>>,
	lastShared: string,
	room: PptxSlide[],
): void {
	flushSync(() => setSlides((current) => adoptRoomSlides(lastShared, current, room)));
}
