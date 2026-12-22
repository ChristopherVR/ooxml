import {
	createBlankSlide,
	makeSlideId,
	pendingSlidesIntact,
	remapZoomTargets,
	insertSlidePaste,
	applySlidePasteTemplates,
} from 'ooxml-ui/pptx';
import type { SlidePasteRequest } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { duplicateSlide as duplicateCoreSlide } from 'pptx-viewer-core';
import type { Ref } from 'vue';

/**
 * `useSlideOperations`: slide-level CRUD for the Vue editor.
 *
 * Vue port of the slide-management subset of the React
 * `useSlideManagement` hook. Each operation snapshots undo/redo history
 * *first* (via the supplied `pushHistory`) and then reassigns
 * `slides.value` with a fresh array so that `shallowRef`-backed slide
 * state triggers reactivity. `activeSlideIndex` is adjusted to keep a
 * sensible slide focused after the mutation.
 *
 * Blank slides are created via a minimal object literal matching the
 * `PptxSlide` shape (the same approach the React `handleAddSlide` uses):
 * a fresh `id`, empty `rId`, `slideNumber` and an empty `elements` array.
 * Duplication reuses the framework-agnostic `duplicateSlide` helper from
 * `pptx-viewer-core` for a deep, reference-independent copy.
 */
export interface UseSlideOperationsInput {
	/** Reactive slide list (typically a `shallowRef<PptxSlide[]>`). */
	slides: Ref<PptxSlide[]>;
	/** Index of the currently focused slide. */
	activeSlideIndex: Ref<number>;
	/** Snapshot current state onto the undo stack before mutating. */
	pushHistory: () => void;
	templateElementsBySlideId?: Ref<Record<string, PptxElement[]>>;
}

export interface UseSlideOperationsResult {
	/** Insert after the given index, or after the active slide when omitted. */
	addSlide: (afterIndex?: number) => void;
	/** Remove the slide at `index` (no-op when only one slide remains). */
	deleteSlide: (index: number) => void;
	/** Deep-clone the slide at `index` and insert the copy right after it. */
	duplicateSlide: (index: number) => void;
	pasteSlides: (request: SlidePasteRequest) => void;
	/** Reorder the slide at `from` to position `to`. */
	moveSlide: (from: number, to: number) => void;
}

export function useSlideOperations(input: UseSlideOperationsInput): UseSlideOperationsResult {
	const { slides, activeSlideIndex, pushHistory } = input;

	/** `next` reached a slide that has not parsed yet: the write is refused, so it is no step. */
	const refused = (next: PptxSlide[]): boolean => {
		if (pendingSlidesIntact(next)) {
			return false;
		}
		slides.value = next;
		return true;
	};

	const addSlide = (afterIndex = activeSlideIndex.value): void => {
		pushHistory();
		const next = [...slides.value];
		const insertAt = Math.max(0, Math.min(afterIndex + 1, next.length));
		next.splice(insertAt, 0, createBlankSlide(next.length + 1));
		slides.value = next;
		activeSlideIndex.value = insertAt;
	};

	const deleteSlide = (index: number): void => {
		if (slides.value.length <= 1 || index < 0 || index >= slides.value.length) {
			return;
		}
		pushHistory();
		const next = [...slides.value];
		next.splice(index, 1);
		slides.value = next;
		activeSlideIndex.value = Math.max(0, Math.min(activeSlideIndex.value, next.length - 1));
	};

	const duplicateSlide = (index: number): void => {
		if (index < 0 || index >= slides.value.length) {
			return;
		}
		const source = slides.value[index];
		const copy: PptxSlide = {
			...duplicateCoreSlide(source, slides.value.length + 1),
			id: makeSlideId(),
		};
		const next = [...slides.value];
		next.splice(index + 1, 0, copy);
		if (refused(next)) {
			return;
		}
		pushHistory();
		slides.value = next;
		activeSlideIndex.value = index + 1;
	};

	const moveSlide = (from: number, to: number): void => {
		const length = slides.value.length;
		if (from === to || from < 0 || from >= length || to < 0 || to >= length) {
			return;
		}
		pushHistory();
		const next = [...slides.value];
		const [moved] = next.splice(from, 1);
		next.splice(to, 0, moved);
		slides.value = remapZoomTargets(slides.value, next);
		activeSlideIndex.value = to;
	};

	const pasteSlides = (request: SlidePasteRequest): void => {
		if (!request.copies.length) {
			return;
		}
		const next = insertSlidePaste(slides.value, request);
		if (refused(next)) {
			return;
		}
		pushHistory();
		slides.value = next;
		if (input.templateElementsBySlideId) {
			input.templateElementsBySlideId.value = applySlidePasteTemplates(
				input.templateElementsBySlideId.value,
				request,
			);
		}
		activeSlideIndex.value = request.insertAt;
	};
	return { addSlide, deleteSlide, duplicateSlide, pasteSlides, moveSlide };
}
