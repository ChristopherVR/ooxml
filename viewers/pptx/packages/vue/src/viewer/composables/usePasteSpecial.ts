import type { ElementClipboardPayload, PastedElement, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	findCanvasElementNode,
	pasteCopies,
	pastedPictures,
	rasterizeElementToDataUrl,
	reformatPasted,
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
import { ref, shallowRef } from 'vue';
import type { Ref, ShallowRef } from 'vue';

import { renderToCanvas } from '../../lib/canvas-export';
import type { EditorOperations } from './useEditorOperations';
import type { PasteClipboard } from './useElementClipboard';

export interface UsePasteSpecialInput {
	clipboard: Ref<ElementClipboardPayload | null>;
	/** Paste through the clipboard, which makes a copy from another file part of this one. */
	pasteClipboard?: PasteClipboard;
	ops: Pick<EditorOperations, 'addElements' | 'replaceElements'>;
}

export interface UsePasteSpecialResult {
	isPasteSpecialDialogOpen: Ref<boolean>;
	openPasteSpecialDialog: () => void;
	closePasteSpecialDialog: () => void;
	/** Ctrl+Alt+V / dialog OK: paste the clipboard elements in the chosen format. */
	pasteWithFormat: (format: PasteSpecialFormat) => Promise<void>;
	/** What the Paste Options toolbar shown after a paste reformats; it is anchored to the first. */
	pasteOptionsToolbar: ShallowRef<PastedElement[] | null>;
	/** Record an ordinary paste's result so the toolbar has something to reformat. */
	notePastedElements: (pasted: PastedElement[]) => void;
	/** Re-derive the pasted elements in `format` from their frozen source clones. */
	reformatPastedElements: (format: PasteSpecialFormat) => Promise<void>;
	dismissPasteOptionsToolbar: () => void;
}

/** The mounted DOM node for `elementId`, matching the context-menu's own lookup. */
function findElementNode(elementId: string): HTMLElement | null {
	return findCanvasElementNode(document, elementId);
}

/** Rasterise the mounted node for `elementId` to a PNG data URL, or null if unmounted. */
export async function rasterizePastedNode(elementId: string): Promise<string | null> {
	const node = findElementNode(elementId);
	if (!node) {
		return null;
	}
	const rect = node.getBoundingClientRect();
	const width = rect.width || node.offsetWidth;
	const height = rect.height || node.offsetHeight;
	return rasterizeElementToDataUrl(node, width, height, document, {
		scale: 2,
		html2canvasFallback: (sourceRect, outputSize) =>
			renderToCanvas(node, {
				scale: outputSize.width / (sourceRect.width || 1),
				x: sourceRect.x,
				y: sourceRect.y,
				width: sourceRect.width,
				height: sourceRect.height,
				useCORS: true,
				allowTaint: true,
				logging: false,
			}),
	});
}

export function usePasteSpecial(input: UsePasteSpecialInput): UsePasteSpecialResult {
	const { clipboard, ops } = input;
	const isPasteSpecialDialogOpen = ref(false);
	// shallowRef: the state holds unmodified PptxElement clones that
	// `structuredClone` must be able to clone on
	// the next choice; a deep-reactive `ref()` wraps it in a Proxy first, which
	// `structuredClone` cannot clone (the same gotcha `useElementClipboard`'s
	// own clipboard buffer documents).
	const pasteOptionsToolbar = shallowRef<PastedElement[] | null>(null);

	function openPasteSpecialDialog(): void {
		if (clipboard.value) {
			isPasteSpecialDialogOpen.value = true;
		}
	}
	function closePasteSpecialDialog(): void {
		isPasteSpecialDialogOpen.value = false;
	}
	function dismissPasteOptionsToolbar(): void {
		pasteOptionsToolbar.value = null;
	}
	function notePastedElements(pasted: PastedElement[]): void {
		pasteOptionsToolbar.value = pasted;
	}

	async function pasteWithFormat(format: PasteSpecialFormat): Promise<void> {
		isPasteSpecialDialogOpen.value = false;
		let inserted: Promise<void> | undefined;
		const insert = (elements: readonly PptxElement[]): void => {
			inserted = insertWithFormat(elements, format);
		};
		if (input.pasteClipboard) {
			await input.pasteClipboard(insert, format);
		} else if (clipboard.value) {
			insert(clipboard.value.elements);
		}
		await inserted;
	}

	async function insertWithFormat(
		elements: readonly PptxElement[],
		format: PasteSpecialFormat,
	): Promise<void> {
		const { inserted, pasted } = pasteCopies(elements, format);
		ops.addElements(inserted);
		pasteOptionsToolbar.value = pasted;
		if (format === 'picture') {
			await new Promise<void>((resolve) => {
				requestAnimationFrame(() => resolve());
			});
			ops.replaceElements(await pastedPictures(pasted, rasterizePastedNode));
		}
	}

	async function reformatPastedElements(format: PasteSpecialFormat): Promise<void> {
		const pasted = pasteOptionsToolbar.value;
		if (pasted) {
			ops.replaceElements(
				format === 'picture'
					? await pastedPictures(pasted, rasterizePastedNode)
					: reformatPasted(pasted, format),
			);
		}
	}

	return {
		isPasteSpecialDialogOpen,
		openPasteSpecialDialog,
		closePasteSpecialDialog,
		pasteWithFormat,
		pasteOptionsToolbar,
		notePastedElements,
		reformatPastedElements,
		dismissPasteOptionsToolbar,
	};
}
