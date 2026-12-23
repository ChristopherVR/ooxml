import {
	applyPasteSpecialFormat,
	cloneElementForPaste,
	copyElementsToSystemClipboard,
	isTemplateElementId,
	noteCopySource,
	pasteCopiedElements,
} from 'ooxml-ui/pptx';
import type {
	CompatibilityWarningToast,
	ElementNodeRasterizer,
	PasteSpecialFormat,
	PasteTarget,
} from 'ooxml-ui/pptx';
/**
 * useElementClipboard: the in-memory single-element copy / cut / paste buffer.
 *
 * The paste source stays this in-memory buffer: PowerPoint pastes a shape with
 * all its OOXML fidelity intact, which a text/image clipboard round-trip would
 * flatten. Copy also offers other applications a picture and the text of the
 * selection through the system clipboard (shared `copyElementsToSystemClipboard`).
 * Cloning, descendant re-id and the paste cascade offset go through the shared
 * clipboard codec so this matches paste/duplicate/ungroup everywhere else. An element copied in
 * another file is made part of the open one first (shared `pasteCopiedElements`).
 */
import { cloneElement } from 'pptx-viewer-core';
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import type { ComputedRef, Ref } from 'vue';
import { computed, shallowRef } from 'vue';

export interface UseElementClipboardOptions {
	/** Resolve an element on the active slide (slide content only, not template). */
	findSlideElement: (id: string) => PptxElement | undefined;
	addElement: (element: PptxElement) => void;
	removeElement: (id: string) => void;
	selectedElementIds: Ref<string[]>;
	/** Renders a copied shape for the system clipboard's picture (optional). */
	rasterize?: ElementNodeRasterizer;
	/** The open file: a copy remembers it, since the clipboard outlives it. */
	getHandler?: () => PptxHandler | null | undefined;
	/** Shows what of a copy from another file was left out, or why nothing was pasted. */
	notify?: (toast: CompatibilityWarningToast) => void;
	/** The slides of the open file. */
	getSlides?: () => readonly PptxSlide[];
	/** The slide that is shown, while the file can be edited. */
	getPasteTarget?: () => PasteTarget | undefined;
	/** Add an element to a slide that is not shown (any more). */
	addElementElsewhere?: (slideId: string, element: PptxElement) => void;
}

/**
 * Calls `insert` with the copied element, once that is part of the open file. When another slide is
 * shown by then, the paste goes to its own slide in `format`, without `insert`.
 */
export type PasteClipboard = (
	insert: (element: PptxElement) => void,
	format: PasteSpecialFormat,
) => Promise<void>;

export interface UseElementClipboardResult {
	clipboard: Ref<PptxElement | null>;
	hasClipboard: ComputedRef<boolean>;
	copyElement: (id: string) => void;
	cutElement: (id: string) => void;
	/**
	 * Paste onto the active slide and return the freshly-inserted clone. One that was copied in
	 * another file has to become part of this one first: only `done` gets the clone then.
	 */
	pasteElement: (done?: (pasted: PptxElement) => void) => PptxElement | undefined;
	pasteClipboard: PasteClipboard;
}

export function useElementClipboard(
	options: UseElementClipboardOptions,
): UseElementClipboardResult {
	// shallowRef: a deep-reactive ref() wraps an assigned object in a Proxy,
	// which structuredClone (used by cloneElementForPaste) cannot clone. The
	// clipboard buffer is never rendered field-by-field, so it does not need
	// Vue's deep reactivity.
	const clipboard = shallowRef<PptxElement | null>(null);
	const hasClipboard = computed(() => clipboard.value !== null);

	function copyElement(id: string): void {
		const el = options.findSlideElement(id);
		if (el) {
			const copy = cloneElement(el);
			noteCopySource([copy], options.getHandler?.());
			clipboard.value = copy;
			// Other applications get a picture of the selection and its text (best effort).
			const ids = options.selectedElementIds.value.includes(id)
				? options.selectedElementIds.value
				: [id];
			const elements = ids
				.map((value) => options.findSlideElement(value))
				.filter((value): value is PptxElement => Boolean(value));
			void copyElementsToSystemClipboard({
				elements,
				...(options.rasterize ? { rasterize: options.rasterize } : {}),
			});
		}
	}

	function cutElement(id: string): void {
		copyElement(id);
		options.removeElement(id);
		options.selectedElementIds.value = options.selectedElementIds.value.filter((x) => x !== id);
	}

	const pasteClipboard: PasteClipboard = (insert, format) =>
		pasteCopiedElements({
			elements: () => (clipboard.value ? [clipboard.value] : []),
			deck: () => options.getHandler?.(),
			slides: () => options.getSlides?.() ?? [],
			target: () => options.getPasteTarget?.(),
			replace: ([element]) => {
				clipboard.value = element ?? null;
			},
			notify: (toast) => options.notify?.(toast),
			paste: ([element], elsewhere) => {
				if (element && elsewhere === undefined) {
					insert(element);
				} else if (element && elsewhere !== undefined) {
					const pasted = applyPasteSpecialFormat(cloneElementForPaste(element), format);
					options.addElementElsewhere?.(elsewhere, pasted);
				}
			},
		});

	function pasteElement(done?: (pasted: PptxElement) => void): PptxElement | undefined {
		let pasted: PptxElement | undefined;
		void pasteClipboard((element) => {
			const copy = cloneElementForPaste(element, {
				intoTemplate: isTemplateElementId(element.id),
			});
			options.addElement(copy);
			options.selectedElementIds.value = [copy.id];
			pasted = copy;
			done?.(copy);
		}, 'keep-source-formatting');
		return pasted;
	}

	return { clipboard, hasClipboard, copyElement, cutElement, pasteElement, pasteClipboard };
}
