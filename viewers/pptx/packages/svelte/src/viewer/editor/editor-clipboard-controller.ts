import type { ElementClipboardPayload, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	applyPasteSpecialFormat,
	copyElementsToSystemClipboard,
	noteCopySource,
	pasteCopiedElements,
} from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';

import {
	copyElementToClipboard,
	pasteClipboardElement,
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
			const deck = this.#editor.getHandler();
			noteCopySource([payload.element], deck);
			this.#editor.clipboard = payload;
			// Other applications get a picture of the selection and its text (best effort).
			const selected = this.#editor.selectedElements;
			void copyElementsToSystemClipboard({
				elements: selected.length ? selected : [payload.element],
				rasterize: async (_node, elementId) =>
					(await import('../export/rasterize-picture'))
						.rasterizeCanvasElementDataUrl(elementId)
						.catch(() => null),
				deck,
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
	 * Give `insert` what is on the clipboard: at once, or, when it was copied in another file, after
	 * it has become part of this one (shared `pasteCopiedElements`).
	 */
	#paste(insert: (payload: ElementClipboardPayload) => void): void {
		const editor = this.#editor;
		if (!editor.editable) {
			return;
		}
		void pasteCopiedElements({
			elements: () => (editor.clipboard ? [editor.clipboard.element] : []),
			deck: () => editor.getHandler(),
			replace: ([element]) => {
				if (element && editor.clipboard) {
					editor.clipboard = { ...editor.clipboard, element };
				}
			},
			notify: (toast) => editor.notify(toast),
			paste: () => {
				if (editor.editable && editor.clipboard) {
					insert(editor.clipboard);
				}
			},
		});
	}

	/** Paste the clipboard payload onto the current slide (fresh id, offset, selects it). */
	pasteClipboard(): void {
		this.#paste((clipboard) => {
			const result = pasteClipboardElement(
				[{ id: 'active', elements: this.#editor.activeElements } as EditorState['slides'][number]],
				0,
				clipboard,
				this.#editor.editTemplateMode,
			);
			if (!result) {
				return;
			}
			this.#editor.commitActiveElements(result.slides[0].elements);
			this.#editor.selection.set(result.newId);
			// A plain paste IS "Keep Source Formatting": the clone is its own
			// pristine source, so the Paste Options toolbar's later choices always
			// re-derive from it, never from an already-transformed element.
			const pasted = result.slides[0].elements.find((el) => el.id === result.newId);
			if (pasted) {
				this.#editor.pasteOptionsToolbar = [{ id: pasted.id, sourceClone: pasted }];
			}
		});
	}

	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste the clipboard with
	 * `format` already applied. `done` gets the inserted element's id and its
	 * pristine clone.
	 */
	pasteWithFormat(
		format: PasteSpecialFormat,
		done?: (pasted: { id: string; sourceClone: PptxElement }) => void,
	): void {
		this.#paste((clipboard) => {
			const result = pasteClipboardElementWithFormat(
				[{ id: 'active', elements: this.#editor.activeElements } as EditorState['slides'][number]],
				0,
				clipboard,
				format,
				this.#editor.editTemplateMode,
			);
			if (!result) {
				return;
			}
			this.#editor.commitActiveElements(result.slides[0].elements);
			this.#editor.selection.set(result.id);
			const pasted = { id: result.id, sourceClone: result.sourceClone };
			this.#editor.pasteOptionsToolbar = [pasted];
			done?.(pasted);
		});
	}

	/** Add elements copied in another window in one undo step, and select them. */
	insertElements(elements: readonly PptxElement[]): void {
		if (!this.#editor.editable) {
			return;
		}
		this.#editor.commitActiveElements([...this.#editor.activeElements, ...elements]);
		this.#editor.selection.setAll(elements.map(({ id }) => id));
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
