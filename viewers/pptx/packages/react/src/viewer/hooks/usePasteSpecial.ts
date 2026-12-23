import type { PastedElement, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	elementIdSelector,
	pasteCopies,
	pastedPictures,
	reformatPasted,
	replaceElementsById,
} from 'ooxml-ui/pptx';
/**
 * usePasteSpecial: Paste Special (Ctrl+Alt+V) + the Paste Options mini-toolbar
 * PowerPoint shows right after an ordinary paste.
 *
 * Both surfaces offer the same four choices (`PASTE_SPECIAL_OPTIONS` in
 * `pptx-viewer-shared`), applied to frozen "source clones" (the clipboard
 * elements as `pasteCopies` already positions and re-ids them).
 * Re-deriving from those frozen clones on every choice, rather than
 * transforming the already-transformed element, is what keeps repeated
 * clicks non-cumulative: picking "Keep Text Only" then "Use Destination
 * Theme" must not compound, it must re-derive from the original paste, which
 * is how PowerPoint's own Paste Options toolbar behaves.
 */
import type { PptxElement } from 'pptx-viewer-core';
import { useCallback, useRef, useState } from 'react';

import { renderElementToRasterDataUrl } from '../utils/export-helpers';
import type { ElementOperations } from './element-operations-types';
import { useCopiedElementsPaste } from './useCopiedElementsPaste';
import type { CopiedElementsPasteInput } from './useCopiedElementsPaste';

export interface UsePasteSpecialInput extends CopiedElementsPasteInput {
	editTemplateMode: boolean;
	ops: ElementOperations;
	markDirty: () => void;
}

export interface UsePasteSpecialResult {
	isPasteSpecialDialogOpen: boolean;
	openPasteSpecialDialog: () => void;
	closePasteSpecialDialog: () => void;
	/** Ctrl+Alt+V / dialog OK: paste the clipboard elements in the chosen format. */
	pasteWithFormat: (format: PasteSpecialFormat) => Promise<void>;
	/** What the Paste Options toolbar shown after a paste reformats; it is anchored to the first. */
	pasteOptionsToolbar: PastedElement[] | null;
	/** Record an ordinary paste's result so the toolbar has something to reformat. */
	notePastedElements: (pasted: PastedElement[]) => void;
	/** Re-derive the pasted elements in `format` from their frozen source clones. */
	reformatPastedElements: (format: PasteSpecialFormat) => Promise<void>;
	dismissPasteOptionsToolbar: () => void;
}

/** The mounted DOM node for `elementId`, matching the "Save as Picture" lookup. */
function findMountedElementNode(elementId: string): HTMLElement | null {
	return document.querySelector<HTMLElement>(
		`${elementIdSelector(elementId)}[data-pptx-element="true"]`,
	);
}

/** Rasterise the mounted node for `elementId` to a PNG data URL, or null if unmounted. */
async function rasterizePastedNode(elementId: string): Promise<string | null> {
	const node = findMountedElementNode(elementId);
	if (!node) {
		return null;
	}
	return renderElementToRasterDataUrl(node, 2);
}

export function usePasteSpecial(input: UsePasteSpecialInput): UsePasteSpecialResult {
	const { clipboardPayload, editTemplateMode, ops, markDirty } = input;
	const [isPasteSpecialDialogOpen, setIsPasteSpecialDialogOpen] = useState(false);
	const [pasteOptionsToolbar, setPasteOptionsToolbar] = useState<PastedElement[] | null>(null);

	const openPasteSpecialDialog = useCallback(() => {
		if (clipboardPayload) {
			setIsPasteSpecialDialogOpen(true);
		}
	}, [clipboardPayload]);
	const closePasteSpecialDialog = useCallback(() => setIsPasteSpecialDialogOpen(false), []);
	const dismissPasteOptionsToolbar = useCallback(() => setPasteOptionsToolbar(null), []);

	/** Put `next` in the place of the pasted elements, in one undo step. */
	const replacePastedElements = useCallback(
		(next: readonly PptxElement[]) => {
			if (next.length > 0) {
				ops.updateActiveElements((els) => replaceElementsById(els, next));
				markDirty();
			}
		},
		[ops, markDirty],
	);

	const pasteClipboard = useCopiedElementsPaste(input);
	const insertWithFormat = useCallback(
		async (elements: readonly PptxElement[], format: PasteSpecialFormat) => {
			const { inserted, pasted } = pasteCopies(elements, format, {
				intoTemplate: editTemplateMode,
			});
			const ids = pasted.map(({ id }) => id);
			ops.updateActiveElements((els) => [...els, ...inserted]);
			ops.applySelection(ids[0], ids);
			markDirty();
			setPasteOptionsToolbar(pasted);
			if (format === 'picture') {
				await new Promise<void>((resolve) => {
					requestAnimationFrame(() => resolve());
				});
				replacePastedElements(await pastedPictures(pasted, rasterizePastedNode));
			}
		},
		[editTemplateMode, ops, markDirty, replacePastedElements],
	);
	// A copy from another file is inserted later, into what is open then.
	const insert = useRef(insertWithFormat);
	insert.current = insertWithFormat;
	const pasteWithFormat = useCallback(
		async (format: PasteSpecialFormat) => {
			setIsPasteSpecialDialogOpen(false);
			let inserted: Promise<void> | undefined;
			await pasteClipboard((elements) => {
				inserted = insert.current(elements, format);
			}, format);
			await inserted;
		},
		[pasteClipboard],
	);

	const reformatPastedElements = useCallback(
		async (format: PasteSpecialFormat) => {
			if (pasteOptionsToolbar) {
				replacePastedElements(
					format === 'picture'
						? await pastedPictures(pasteOptionsToolbar, rasterizePastedNode)
						: reformatPasted(pasteOptionsToolbar, format),
				);
			}
		},
		[pasteOptionsToolbar, replacePastedElements],
	);

	return {
		isPasteSpecialDialogOpen,
		openPasteSpecialDialog,
		closePasteSpecialDialog,
		pasteWithFormat,
		pasteOptionsToolbar,
		notePastedElements: setPasteOptionsToolbar,
		reformatPastedElements,
		dismissPasteOptionsToolbar,
	};
}
