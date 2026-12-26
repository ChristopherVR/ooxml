import type { CompatibilityWarningToast, PastedElement, PasteSpecialFormat } from 'ooxml-ui/pptx';
import {
	applyTableStyleMapChange,
	buildElementClipboardPayload,
	clipboardPayloadOf,
	copyElementsToSystemClipboard,
	elementsToCopy,
	noteCopySource,
	pasteCopiedElements,
	pasteCopies,
	pasteNewerCopy,
	reformatPasted,
	replaceElementsById,
	withClipboardElements,
	withElementsOnSlide,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler } from 'pptx-viewer-core';

import type { Store, ViewerState } from '../state';
import { rasterizeElementNode } from '../ui/context-menu-format-actions';
import { commitSlidePatch } from './commit-slide-patch';
import { getActiveElements, pasteTarget, replaceActiveElements } from './editor-active-elements';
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
	 * What takes elements that were copied in another window: they are this viewer's own copy from
	 * then on, and are pasted. `undefined` while the host does not allow that.
	 */
	elementPaste(): ((elements: readonly PptxElement[]) => void) | undefined;
	/**
	 * Paste Special (Ctrl+Alt+V) / the dialog's OK: paste with `format` applied. Returns the id of
	 * the first inserted element. What was copied in another file has to become part of this one first:
	 * the result is null then, and only `done` gets the ids, with the pristine clones.
	 */
	pasteWithFormat(
		format: PasteSpecialFormat,
		done?: (pasted: PastedElement[]) => void,
	): string | null;
	/**
	 * Re-derive already-pasted elements (the Paste Options toolbar) from their
	 * own pristine source clones. Non-cumulative: every choice starts over from
	 * those clones, matching PowerPoint's own toolbar. "Picture" is handled by
	 * the caller (it needs a DOM rasterize step this module does not perform)
	 * via `replaceElements`.
	 */
	reformatPasted(
		pasted: readonly PastedElement[],
		format: Exclude<PasteSpecialFormat, 'picture'>,
	): void;
	/** Replace elements by id in one undo step, e.g. after rasterizing them to pictures. */
	replaceElements(next: readonly PptxElement[]): void;
}

export interface ClipboardActionsDeps {
	store: Store<ViewerState>;
	ops: EditorOps;
	/** The open file: a copy remembers it, since the clipboard outlives it. */
	getHandler?: () => PptxHandler | null;
	/** The element whose paste events the slide listens to. */
	getPasteRoot?: () => HTMLElement | null;
	/** Whether copied elements also go to viewers in other windows, and come from there. */
	isBetweenWindows?: () => boolean;
}

export function createClipboardActions(deps: ClipboardActionsDeps): ClipboardActions {
	const { store, ops } = deps;
	/** Copy the selection; answers whether there was one. */
	const copySelection = (): boolean => {
		const state = store.get();
		const elements = elementsToCopy(getActiveElements(state), state.selectedElementIds);
		if (elements.length === 0) {
			return false;
		}
		const payload = buildElementClipboardPayload(elements, false);
		noteCopySource(payload.elements, deps.getHandler?.(), state.tableStyleMap);
		store.set({ clipboardPayload: payload });
		// Other applications get a picture of the selection and its text (best effort).
		void copyElementsToSystemClipboard({
			elements: payload.elements,
			betweenWindows: deps.isBetweenWindows?.() === true,
			rasterize: (node) => rasterizeElementNode(node.ownerDocument, node).catch(() => null),
		});
		return true;
	};
	const notify = (toast: CompatibilityWarningToast): void => {
		const others = store.get().compatToasts.filter((entry) => entry.id !== toast.id);
		store.set({ compatToasts: [toast, ...others] });
	};
	const replaceElements = (next: readonly PptxElement[]): void => {
		const state = store.get();
		const current = getActiveElements(state);
		const elements = replaceElementsById(current, next);
		if (elements !== current) {
			commitSlidePatch(deps, replaceActiveElements(state, elements));
		}
	};
	const pasteWithFormat: ClipboardActions['pasteWithFormat'] = (format, done) => {
		if (!pasteTarget(store.get())) {
			return null;
		}
		let newId: string | null = null;
		void pasteCopiedElements({
			elements: () => store.get().clipboardPayload?.elements ?? [],
			deck: () => deps.getHandler?.(),
			slides: () => store.get().slides,
			target: () => pasteTarget(store.get()),
			replace: (elements) => {
				const payload = store.get().clipboardPayload;
				if (payload) {
					store.set({ clipboardPayload: withClipboardElements(payload, elements) });
				}
			},
			notify,
			tableStyles: () => store.get().tableStyleMap,
			setTableStyles: (styles) => {
				const { tableStyleMap, tableStylesToDelete } = store.get();
				store.set({ ...applyTableStyleMapChange({ tableStyleMap, tableStylesToDelete }, styles) });
			},
			paste: (elements, elsewhere) => {
				const state = store.get();
				const isShown = elsewhere === undefined;
				const { inserted, pasted } = pasteCopies(elements, format, {
					intoTemplate: isShown && state.editTemplateMode,
				});
				if (!isShown) {
					commitSlidePatch(deps, {
						slides: withElementsOnSlide(state.slides, elsewhere, inserted),
					});
					return;
				}
				const ids = pasted.map(({ id }) => id);
				const landed = commitSlidePatch(deps, {
					...replaceActiveElements(state, [...getActiveElements(state), ...inserted]),
					selectedElementId: ids.at(-1) ?? null,
					selectedElementIds: ids,
					pasteOptionsToolbar: pasted,
				});
				if (!landed) {
					return;
				}
				newId = ids[0] ?? null;
				done?.(pasted);
			},
		});
		return newId;
	};

	return {
		copy: () => void copySelection(),

		cut() {
			if (store.get().editable && copySelection()) {
				ops.deleteSelected();
			}
		},

		// A plain paste IS "Keep Source Formatting": the clone is its own pristine
		// source, so the Paste Options toolbar's later choices always re-derive
		// from it, never from an already-transformed element.
		elementPaste: () =>
			deps.isBetweenWindows?.()
				? (elements) => {
						store.set({ clipboardPayload: clipboardPayloadOf(elements) });
						pasteWithFormat('keep-source-formatting');
					}
				: undefined,
		paste() {
			const { editable, clipboardPayload } = store.get();
			const pasteOwn = (): void => void pasteWithFormat('keep-source-formatting');
			const root = deps.getPasteRoot?.();
			if (!editable || !pasteNewerCopy(root, clipboardPayload?.elements, pasteOwn, notify)) {
				pasteOwn();
			}
		},
		pasteWithFormat,

		reformatPasted: (pasted, format) => replaceElements(reformatPasted(pasted, format)),
		replaceElements,
	};
}
