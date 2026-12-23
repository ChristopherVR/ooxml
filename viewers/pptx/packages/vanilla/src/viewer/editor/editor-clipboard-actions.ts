import type { CompatibilityWarningToast, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	applyPasteSpecialFormat,
	buildElementClipboardPayload,
	cloneElementForPaste,
	copyElementsToSystemClipboard,
	noteCopySource,
	pasteCopiedElements,
	withElementsOnSlide,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler } from 'pptx-viewer-core';

import type { Store, ViewerState } from '../state';
import { rasterizeElementNode } from '../ui/context-menu-format-actions';
import { commitSlidePatch } from './commit-slide-patch';
import {
	findActiveElementsByIds,
	getActiveElements,
	pasteTarget,
	replaceActiveElements,
} from './editor-active-elements';
import type { EditorOps } from './editor-operations';

/**
 * Cut/copy/paste actions for the ribbon's Home > Clipboard group, backed by
 * the shared `element-clipboard.ts` codec. The in-memory clipboard payload
 * lives on `ViewerState.clipboardPayload` (not a module-level variable) so
 * the ribbon's selection sync can reactively enable/disable the Paste button.
 */
export interface ClipboardActions {
	copy(): void;
	cut(): void;
	paste(): void;
	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste with `format` applied. Returns the id of
	 * the inserted element. One that was copied in another file has to become part of this one first:
	 * the result is null then, and only `done` gets the id, with the pristine clone.
	 */
	pasteWithFormat(
		format: PasteSpecialFormat,
		done?: (pasted: { id: string; sourceClone: PptxElement }) => void,
	): string | null;
	/**
	 * Re-derive an already-pasted element (the Paste Options toolbar) from its
	 * own pristine source clone. Non-cumulative: every choice starts over from
	 * that clone, matching PowerPoint's own toolbar. "Picture" is handled by
	 * the caller (it needs a DOM rasterize step this module does not perform)
	 * via `replaceElement`.
	 */
	reformatPasted(elementId: string, sourceClone: PptxElement, format: PasteSpecialFormat): void;
	/** Replace one element by id, e.g. after rasterizing it to a picture. */
	replaceElement(elementId: string, next: PptxElement): void;
}

export interface ClipboardActionsDeps {
	store: Store<ViewerState>;
	ops: EditorOps;
	/** The open file: a copy remembers it, since the clipboard outlives it. */
	getHandler?: () => PptxHandler | null;
}

export function createClipboardActions(deps: ClipboardActionsDeps): ClipboardActions {
	const { store, ops } = deps;
	/** Other applications get a picture of the selection and its text (best effort). */
	const copyToSystem = (fallback: PptxElement): void => {
		const state = store.get();
		const selected = findActiveElementsByIds(state, state.selectedElementIds);
		void copyElementsToSystemClipboard({
			elements: selected.length ? selected : [fallback],
			rasterize: (node) => rasterizeElementNode(node.ownerDocument, node).catch(() => null),
		});
	};
	const copyElement = (element: PptxElement): void => {
		const payload = buildElementClipboardPayload(element, false);
		noteCopySource([payload.element], deps.getHandler?.());
		store.set({ clipboardPayload: payload });
		copyToSystem(element);
	};
	const notify = (toast: CompatibilityWarningToast): void => {
		const others = store.get().compatToasts.filter((entry) => entry.id !== toast.id);
		store.set({ compatToasts: [toast, ...others] });
	};
	const pasteWithFormat: ClipboardActions['pasteWithFormat'] = (format, done) => {
		if (!pasteTarget(store.get())) {
			return null;
		}
		let newId: string | null = null;
		void pasteCopiedElements({
			elements: () => {
				const payload = store.get().clipboardPayload;
				return payload ? [payload.element] : [];
			},
			deck: () => deps.getHandler?.(),
			slides: () => store.get().slides,
			target: () => pasteTarget(store.get()),
			replace: ([element]) => {
				const payload = store.get().clipboardPayload;
				if (element && payload) {
					store.set({ clipboardPayload: { ...payload, element } });
				}
			},
			notify,
			paste: ([element], elsewhere) => {
				if (!element) {
					return;
				}
				const state = store.get();
				const isShown = elsewhere === undefined;
				const sourceClone = cloneElementForPaste(element, {
					intoTemplate: isShown && state.editTemplateMode,
				});
				// "Picture" is inserted as the plain clone first (there is nothing to
				// rasterize before it is mounted); every other format applies immediately.
				const inserted =
					format === 'picture' ? sourceClone : applyPasteSpecialFormat(sourceClone, format);
				if (!isShown) {
					commitSlidePatch(deps, {
						slides: withElementsOnSlide(state.slides, elsewhere, [inserted]),
					});
					return;
				}
				const pasted = { id: inserted.id, sourceClone };
				const landed = commitSlidePatch(deps, {
					...replaceActiveElements(state, [...getActiveElements(state), inserted]),
					selectedElementId: inserted.id,
					selectedElementIds: [inserted.id],
					pasteOptionsToolbar: [pasted],
				});
				if (!landed) {
					return;
				}
				newId = inserted.id;
				done?.(pasted);
			},
		});
		return newId;
	};

	return {
		copy() {
			const el = ops.selectedElement(store.get());
			if (el) {
				copyElement(el);
			}
		},

		cut() {
			const state = store.get();
			const el = ops.selectedElement(state);
			if (!state.editable || !el) {
				return;
			}
			copyElement(el);
			ops.deleteSelected();
		},

		// A plain paste IS "Keep Source Formatting": the clone is its own pristine
		// source, so the Paste Options toolbar's later choices always re-derive
		// from it, never from an already-transformed element.
		paste: () => void pasteWithFormat('keep-source-formatting'),
		pasteWithFormat,

		reformatPasted(elementId, sourceClone, format) {
			if (format === 'picture') {
				return;
			}
			replaceElement(store, ops, elementId, applyPasteSpecialFormat(sourceClone, format));
		},

		replaceElement(elementId, next) {
			replaceElement(store, ops, elementId, next);
		},
	};
}

/** Replace one element by id on the active slide/template store, e.g. after rasterizing it to a picture. */
function replaceElement(
	store: Store<ViewerState>,
	ops: EditorOps,
	elementId: string,
	next: PptxElement,
): void {
	const state = store.get();
	ops.pushHistory();
	store.set(
		replaceActiveElements(
			state,
			getActiveElements(state).map((el) => (el.id === elementId ? next : el)),
		),
	);
	ops.commitChange();
}
