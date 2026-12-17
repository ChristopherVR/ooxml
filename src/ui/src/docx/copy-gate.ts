/**
 * `capabilities.copy` off: content must not leave the document by the clipboard or by a drag.
 *
 * Dragging with copy off. ProseMirror's own dragstart puts the selection's HTML
 * and text on the drag, and the browser adds a dragged picture's bitmap as a file, which another
 * application would take as a copy. The guard runs after it and keeps the drag inside the
 * document: every item is removed, files included (ProseMirror moves its own slice, held on the
 * view, not read back from the drag, so a picture or text still moves on an in-document drop),
 * and a drag that would still carry something out (a browser that keeps the file) or that cannot
 * move anything (a read-only story) does not start.
 */
import type { EditorView } from 'prosemirror-view';
import { hasOwnClipboard } from '../embedding/own-clipboard';
import type { EditorCore } from './editor-core';

/** A private type, so the drag carries no document content and still starts in every browser. */
export const DOCX_INTERNAL_DRAG = 'application/x-ooxml-docx-drag';

export function guardCopyBlockedDrag(event: DragEvent, view: EditorView | undefined): void {
	const data = event.dataTransfer;
	if (!data) return;
	data.clearData();
	// `clearData` leaves files (a dragged picture) in place in current Chromium; clearing the item
	// list removes them as well.
	data.items?.clear();
	const carriesFiles =
		[...(data.items ?? [])].some((item) => item.kind === 'file') || data.types.includes('Files');
	if (!view || view.isDestroyed || !view.editable || !view.dragging || carriesFiles) {
		event.preventDefault();
		// No dragend follows a refused drag: drop the slice, or a later drop would insert it.
		if (view && !view.isDestroyed) view.dragging = null;
		return;
	}
	data.setData(DOCX_INTERNAL_DRAG, '1');
	data.effectAllowed = 'move';
}

/** Attaches the copy, cut and drag gates to the editor element, with or without its chrome. */
export function attachCopyGate(core: EditorCore): void {
	const { element } = core;
	const blocked = () => core.viewOptions.customization.blockCopy;
	// The capture phase reaches the host before the editing surface, so neither the editor nor
	// the browser copies. Search boxes and the host's own File tab pages keep their clipboard.
	for (const type of ['copy', 'cut'] as const)
		element.addEventListener(
			type,
			(event) => {
				if (!blocked() || hasOwnClipboard(event)) return;
				event.preventDefault();
				event.stopPropagation();
			},
			true,
		);
	// This bubbles after ProseMirror's own dragstart, so the slice an in-document move uses is
	// already recorded on the view.
	element.addEventListener('dragstart', (event) => {
		if (blocked() && !hasOwnClipboard(event)) guardCopyBlockedDrag(event, core.targetView());
	});
}
