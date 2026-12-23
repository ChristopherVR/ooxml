import type { PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	applyPasteSpecialFormat,
	copyElementsToSystemClipboard,
	noteCopySource,
	pasteCopiedElements,
	pasteLayer,
	withElementsOnSlide,
} from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';

import {
	copyElementToClipboard,
	pasteClipboardElementWithFormat,
	replaceSlideElement,
} from './editor-clipboard';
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

	/** Copy the primary selected element to the clipboard (works read-only, like React). */
	copySelected(): void {
		const id = this.#editor.selectedElementId;
		if (!id) {
			return;
		}
		const payload = copyElementToClipboard(
			[{ id: 'active', elements: this.#editor.activeElements } as EditorState['slides'][number]],
			0,
			id,
		);
		if (payload) {
			noteCopySource([payload.element], this.#editor.getHandler());
			this.#editor.clipboard = payload;
			// Other applications get a picture of the selection and its text (best effort).
			const selected = this.#editor.selectedElements;
			void copyElementsToSystemClipboard({
				elements: selected.length ? selected : [payload.element],
				rasterize: async (_node, elementId) =>
					(await import('../export/rasterize-picture'))
						.rasterizeCanvasElementDataUrl(elementId)
						.catch(() => null),
			});
		}
	}

	/** Copy the primary selected element then delete it (with history). */
	cutSelected(): void {
		if (!this.#editor.editable) {
			return;
		}
		this.copySelected();
		this.#editor.deleteSelected();
	}

	/**
	 * Paste the clipboard payload onto the current slide (fresh id, offset, selects it). A plain
	 * paste IS "Keep Source Formatting": the clone is its own pristine source, so the Paste Options
	 * toolbar's later choices always re-derive from it, never from an already-transformed element.
	 */
	pasteClipboard(): string | null {
		return this.pasteWithFormat('keep-source-formatting');
	}

	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste the clipboard with `format` already
	 * applied. Returns the id of the inserted element. One that was copied in another file has to
	 * become part of this one first (shared `pasteCopiedElements`): it returns null then, and only
	 * `done` tells the id, with the pristine clone.
	 */
	pasteWithFormat(
		format: PasteSpecialFormat,
		done?: (pasted: { id: string; sourceClone: PptxElement }) => void,
	): string | null {
		const editor = this.#editor;
		const copied = editor.clipboard;
		if (!editor.editable || !copied) {
			return null;
		}
		let newId: string | null = null;
		void pasteCopiedElements({
			elements: () => (editor.clipboard ? [editor.clipboard.element] : []),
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
			replace: ([element]) => {
				if (element && editor.clipboard) {
					editor.clipboard = { ...editor.clipboard, element };
				}
			},
			notify: (toast) => editor.notify(toast),
			paste: ([element], elsewhere) => {
				if (!element) {
					return;
				}
				const elements = elsewhere === undefined ? editor.activeElements : [];
				const result = pasteClipboardElementWithFormat(
					[{ id: 'active', elements } as unknown as EditorState['slides'][number]],
					0,
					{ ...copied, element },
					format,
					elsewhere === undefined && editor.editTemplateMode,
				);
				if (!result) {
					return;
				}
				if (elsewhere !== undefined) {
					const pasted = result.slides[0].elements;
					editor.commitSlides(withElementsOnSlide(editor.slides, elsewhere, pasted));
					return;
				}
				editor.commitActiveElements(result.slides[0].elements);
				editor.selection.set(result.id);
				const pasted = { id: result.id, sourceClone: result.sourceClone };
				editor.pasteOptionsToolbar = [pasted];
				newId = result.id;
				done?.(pasted);
			},
		});
		return newId;
	}

	/**
	 * Re-derive an already-pasted element (the Paste Options toolbar) from its
	 * own pristine source clone. Non-cumulative: every choice starts over from
	 * the clone `pasteClipboard`/`pasteWithFormat` recorded, matching
	 * PowerPoint's own toolbar. "Picture" is handled by the caller (it needs a
	 * DOM rasterize step this controller does not perform) via `replaceElement`.
	 */
	reformatPasted(elementId: string, sourceClone: PptxElement, format: PasteSpecialFormat): void {
		if (format === 'picture') {
			return;
		}
		const next = applyPasteSpecialFormat(sourceClone, format);
		this.replaceElement(elementId, next);
	}

	/** Replace one element by id, e.g. after rasterizing it to a picture. */
	replaceElement(elementId: string, next: PptxElement): void {
		this.#editor.commitActiveElements(
			replaceSlideElement(
				[{ id: 'active', elements: this.#editor.activeElements } as EditorState['slides'][number]],
				0,
				elementId,
				next,
			)[0].elements,
		);
	}
}
