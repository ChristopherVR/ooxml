import {
	buildElementClipboardPayload,
	clipboardPayloadOf,
	copyElementsToSystemClipboard,
	elementsToCopy,
	noteCopySource,
	pasteCopiedElements,
	pasteCopies,
	withClipboardElements,
} from 'ooxml-ui/pptx';
import type {
	CompatibilityWarningToast,
	ElementClipboardPayload,
	ElementNodeRasterizer,
	PastedElement,
	PasteSpecialFormat,
	PasteTarget,
} from 'ooxml-ui/pptx';
/**
 * useElementClipboard: the in-memory copy / cut / paste buffer.
 *
 * The paste source stays this in-memory buffer: PowerPoint pastes a shape with
 * all its OOXML fidelity intact, which a text/image clipboard round-trip would
 * flatten. Copy also offers other applications a picture and the text of the
 * selection through the system clipboard (shared `copyElementsToSystemClipboard`).
 * Cloning, descendant re-id and the paste cascade offset go through the shared
 * clipboard codec so this matches paste/duplicate/ungroup everywhere else. What was copied in
 * another file is made part of the open one first (shared `pasteCopiedElements`).
 */
import type { ParsedTableStyleMap, PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import type { ComputedRef, Ref } from 'vue';
import { computed, shallowRef } from 'vue';

export interface UseElementClipboardOptions {
	/** What is on the active slide (slide content only, not template). */
	getSlideElements: () => readonly PptxElement[];
	/** The layer selected when the user pastes on the active slide. */
	editTemplateMode?: Readonly<Ref<boolean>>;
	/** Add elements to the active slide and select them, as one undo step. */
	addElements: (elements: readonly PptxElement[]) => void;
	/** Remove elements from the active slide and the selection, as one undo step. */
	removeElements: (ids: readonly string[]) => void;
	selectedElementIds: Ref<string[]>;
	/** Renders a copied shape for the system clipboard's picture (optional). */
	rasterize?: ElementNodeRasterizer;
	/** The open file: a copy remembers it, since the clipboard outlives it. */
	getHandler?: () => PptxHandler | null | undefined;
	/** Shows what of a copy from another file was left out, or why nothing was pasted. */
	notify?: (toast: CompatibilityWarningToast) => void;
	/** The table styles of the open file, and how to take over those that come with a table. */
	getTableStyles?: () => ParsedTableStyleMap | undefined;
	setTableStyles?: (styles: ParsedTableStyleMap) => void;
	/** The slides of the open file. */
	getSlides?: () => readonly PptxSlide[];
	/** The slide that is shown, while the file can be edited. */
	getPasteTarget?: () => PasteTarget | undefined;
	/** Add elements to a slide that is not shown (any more). */
	addElementsElsewhere?: (slideId: string, elements: readonly PptxElement[]) => void;
	/** Whether copied elements also go to viewers in other windows. */
	isBetweenWindows?: () => boolean;
}

/**
 * Calls `insert` with the copied elements, once these are part of the open file. When another slide is
 * shown by then, the paste goes to its own slide in `format`, without `insert`.
 */
export type PasteClipboard = (
	insert: (elements: readonly PptxElement[]) => void,
	format: PasteSpecialFormat,
) => Promise<void>;

export interface UseElementClipboardResult {
	clipboard: Ref<ElementClipboardPayload | null>;
	hasClipboard: ComputedRef<boolean>;
	/** Copy the selection that `id` is in, or, when it is not selected, that object alone. */
	copyElement: (id: string) => void;
	/** {@link copyElement}, then remove what was copied. */
	cutElement: (id: string) => void;
	/**
	 * Paste onto the active slide. What was copied in another file has to become part of this one
	 * first, so `done` gets the result, which can be later.
	 */
	pasteElement: (done?: (pasted: PastedElement[]) => void) => void;
	pasteClipboard: PasteClipboard;
	/** Put elements that were copied in another window on the clipboard. */
	receive: (elements: readonly PptxElement[]) => void;
}

export function useElementClipboard(
	options: UseElementClipboardOptions,
): UseElementClipboardResult {
	// shallowRef: a deep-reactive ref() wraps an assigned object in a Proxy,
	// which structuredClone (used by pasteCopies) cannot clone. The
	// clipboard buffer is never rendered field-by-field, so it does not need
	// Vue's deep reactivity.
	const clipboard = shallowRef<ElementClipboardPayload | null>(null);
	const hasClipboard = computed(() => clipboard.value !== null);

	/** The ids a command on `id` is about. */
	const idsFor = (id: string): string[] => {
		const selected = options.selectedElementIds.value;
		return selected.includes(id) ? [...selected] : [id];
	};

	function copyIds(ids: readonly string[]): void {
		const elements = elementsToCopy(options.getSlideElements(), ids);
		if (elements.length === 0) {
			return;
		}
		const payload = buildElementClipboardPayload(elements, false);
		noteCopySource(payload.elements, options.getHandler?.(), options.getTableStyles?.());
		clipboard.value = payload;
		// Other applications get a picture of the selection and its text (best effort).
		void copyElementsToSystemClipboard({
			elements: payload.elements,
			betweenWindows: options.isBetweenWindows?.() === true,
			...(options.rasterize ? { rasterize: options.rasterize } : {}),
		});
	}

	const copyElement = (id: string): void => copyIds(idsFor(id));

	function cutElement(id: string): void {
		const ids = idsFor(id);
		copyIds(ids);
		options.removeElements(ids);
	}

	const pasteClipboard: PasteClipboard = (insert, format) =>
		pasteCopiedElements({
			elements: () => clipboard.value?.elements ?? [],
			deck: () => options.getHandler?.(),
			slides: () => options.getSlides?.() ?? [],
			target: () => options.getPasteTarget?.(),
			replace: (elements) => {
				if (clipboard.value) {
					clipboard.value = withClipboardElements(clipboard.value, elements);
				}
			},
			notify: (toast) => options.notify?.(toast),
			tableStyles: () => options.getTableStyles?.(),
			setTableStyles: (styles) => options.setTableStyles?.(styles),
			paste: (elements, elsewhere) => {
				if (elsewhere === undefined) {
					insert(elements);
				} else {
					options.addElementsElsewhere?.(elsewhere, pasteCopies(elements, format).inserted);
				}
			},
		});

	function pasteElement(done?: (pasted: PastedElement[]) => void): void {
		void pasteClipboard((elements) => {
			const { inserted, pasted } = pasteCopies(elements, 'keep-source-formatting', {
				intoTemplate: options.editTemplateMode?.value ?? false,
			});
			options.addElements(inserted);
			done?.(pasted);
		}, 'keep-source-formatting');
	}

	const receive = (elements: readonly PptxElement[]): void => {
		clipboard.value = clipboardPayloadOf(elements);
	};

	return {
		clipboard,
		hasClipboard,
		copyElement,
		cutElement,
		pasteElement,
		pasteClipboard,
		receive,
	};
}
