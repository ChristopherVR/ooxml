import type { PastedElement, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	buildElementClipboardPayload,
	clipboardPayloadOf,
	copyElementsToSystemClipboard,
	elementsToCopy,
	noteCopySource,
	pasteCopiedElements,
	pasteCopies,
	pasteNewerCopy,
	pasteLayer,
	reformatPasted,
	replaceElementsById,
	withClipboardElements,
	withElementsOnSlide,
} from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';

import type { EditorState } from './editor-state.svelte';

/**
 * Ctrl+C/X/V and the Home tab's Clipboard group, split out of `EditorState`
 * to keep it under the repo's 300-LOC budget. Operates entirely through
 * `EditorState`'s public surface (`slides`, `selection`, `currentSlideIndex`,
 * `commitSlides`), the same contract a component would use.
 */
export class EditorClipboardController {
	readonly #editor: EditorState;

	constructor(editor: EditorState) {
		this.#editor = editor;
	}

	/** Copy the selected elements to the clipboard (works read-only, like React). */
	copySelected(): void {
		const elements = elementsToCopy(this.#editor.activeElements, this.#editor.selection.ids);
		if (elements.length === 0) {
			return;
		}
		const payload = buildElementClipboardPayload(elements, false);
		noteCopySource(
			payload.elements,
			this.#editor.getHandler(),
			this.#editor.getTableStyleOptions().tableStyles,
		);
		this.#editor.clipboard = payload;
		// Other applications get a picture of the selection and its text (best effort).
		void copyElementsToSystemClipboard({
			elements: payload.elements,
			betweenWindows: this.#editor.isBetweenWindows(),
			rasterize: async (_node, elementId) =>
				(await import('../export/rasterize-picture'))
					.rasterizeCanvasElementDataUrl(elementId)
					.catch(() => null),
		});
	}

	/** Copy the selected elements then delete them (with history). */
	cutSelected(): void {
		if (!this.#editor.editable) {
			return;
		}
		this.copySelected();
		this.#editor.deleteSelected();
	}

	/**
	 * Paste the clipboard payload onto the current slide (fresh ids, offset, selects them). A plain
	 * paste IS "Keep Source Formatting": the clone is its own pristine source, so the Paste Options
	 * toolbar's later choices always re-derive from it, never from an already-transformed element.
	 * With nothing copied in the viewer, or something newer elsewhere, that is read from the system
	 * clipboard and pasted.
	 */
	pasteClipboard(): string | null {
		const editor = this.#editor;
		const pasteOwn = (): string | null => this.pasteWithFormat('keep-source-formatting');
		const isTaken =
			editor.editable &&
			pasteNewerCopy(editor.pasteRoot(), editor.clipboard?.elements, pasteOwn, (toast) =>
				editor.notify(toast),
			);
		return isTaken ? null : pasteOwn();
	}

	/**
	 * What takes elements that were copied in another window: they are this viewer's own copy from then
	 * on, and are pasted. `undefined` while the host does not allow that.
	 */
	elementPaste(): ((elements: readonly PptxElement[]) => void) | undefined {
		if (!this.#editor.isBetweenWindows()) {
			return undefined;
		}
		return (elements) => {
			this.#editor.clipboard = clipboardPayloadOf(elements);
			this.pasteWithFormat('keep-source-formatting');
		};
	}

	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste the clipboard with `format` already
	 * applied. Returns the id of the first inserted element. What was copied in another file has to
	 * become part of this one first (shared `pasteCopiedElements`): it returns null then, and only
	 * `done` tells the ids, with the pristine clones.
	 */
	pasteWithFormat(
		format: PasteSpecialFormat,
		done?: (pasted: PastedElement[]) => void,
	): string | null {
		const editor = this.#editor;
		if (!editor.editable || !editor.clipboard) {
			return null;
		}
		let newId: string | null = null;
		void pasteCopiedElements({
			elements: () => editor.clipboard?.elements ?? [],
			deck: () => editor.getHandler(),
			slides: () => editor.slides,
			target: () => {
				const slide = editor.slides[editor.currentSlideIndex];
				return editor.editable && slide
					? {
							slideId: slide.id,
							layer: pasteLayer(editor.masterViewTarget, editor.editTemplateMode),
						}
					: undefined;
			},
			replace: (elements) => {
				if (editor.clipboard) {
					editor.clipboard = withClipboardElements(editor.clipboard, elements);
				}
			},
			notify: (toast) => editor.notify(toast),
			tableStyles: () => editor.getTableStyleOptions().tableStyles,
			setTableStyles: (styles) => editor.changeTableStyles(styles),
			paste: (elements, elsewhere) => {
				const { inserted, pasted } = pasteCopies(elements, format, {
					intoTemplate: elsewhere === undefined && editor.editTemplateMode,
				});
				if (elsewhere !== undefined) {
					editor.commitSlides(withElementsOnSlide(editor.slides, elsewhere, inserted));
					return;
				}
				editor.commitActiveElements([...editor.activeElements, ...inserted]);
				editor.selection.setAll(pasted.map(({ id }) => id));
				editor.pasteOptionsToolbar = pasted;
				newId = pasted[0]?.id ?? null;
				done?.(pasted);
			},
		});
		return newId;
	}

	/**
	 * Re-derive already-pasted elements (the Paste Options toolbar) from their
	 * own pristine source clones. Non-cumulative: every choice starts over from
	 * the clones `pasteClipboard`/`pasteWithFormat` recorded, matching
	 * PowerPoint's own toolbar. "Picture" is handled by the caller (it needs a
	 * DOM rasterize step this controller does not perform) via `replaceElements`.
	 */
	reformatPasted(
		pasted: readonly PastedElement[],
		format: Exclude<PasteSpecialFormat, 'picture'>,
	): void {
		this.replaceElements(reformatPasted(pasted, format));
	}

	/** Replace elements by id in one undo step, e.g. after rasterizing them to pictures. */
	replaceElements(next: readonly PptxElement[]): void {
		const current = this.#editor.activeElements;
		const elements = replaceElementsById(current, next);
		if (elements !== current) {
			this.#editor.commitActiveElements(elements);
		}
	}
}
