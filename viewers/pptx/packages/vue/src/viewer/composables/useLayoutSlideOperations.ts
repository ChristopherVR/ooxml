import { placeInsertedLayout } from 'ooxml-ui/pptx';
import { createEditorId } from 'pptx-viewer-core';
import type { PptxHandler, PptxLayoutPreview, PptxSlide } from 'pptx-viewer-core';
import type { Ref, ShallowRef } from 'vue';

import { commitSlides } from './commit-slides';
import type { TemplateElementMap } from './template-editing';

interface Input {
	slides: Ref<PptxSlide[]>;
	activeSlideIndex: Ref<number>;
	handler: ShallowRef<PptxHandler | null>;
	pushHistory: () => void;
	templateElementsBySlideId?: Ref<TemplateElementMap>;
}

export function useLayoutSlideOperations(input: Input) {
	const { slides, activeSlideIndex, handler, pushHistory, templateElementsBySlideId } = input;

	async function loadLayoutPreviews(): Promise<PptxLayoutPreview[]> {
		return handler.value ? handler.value.getLayoutPreviews() : [];
	}

	async function applyLayoutToActiveSlide(layoutPath: string): Promise<void> {
		const h = handler.value;
		const index = activeSlideIndex.value;
		const target = slides.value[index];
		if (!h || !target) {
			return;
		}
		// The core replaces the slide in the array it is given: a copy keeps `slides` as it was until
		// the history step below records it.
		const updated = await h
			.applyLayoutToSlide(index, layoutPath, slides.value.slice())
			.catch(() => null);
		if (!updated || slides.value[index]?.id !== target.id) {
			return;
		}
		const elements = templateElementsBySlideId
			? await h.getTemplateElementsForSlide(updated.id).catch(() => [])
			: undefined;
		if (slides.value[index]?.id !== target.id) {
			return;
		}
		const next = slides.value.slice();
		next[index] = updated;
		if (!commitSlides(slides, next, pushHistory)) {
			return;
		}
		if (templateElementsBySlideId) {
			templateElementsBySlideId.value = {
				...templateElementsBySlideId.value,
				[updated.id]: elements ?? [],
			};
		}
	}

	async function insertSlideFromLayout(layoutPath: string, layoutName?: string): Promise<void> {
		const insertAt = activeSlideIndex.value + 1;
		pushHistory();
		const draft = {
			id: createEditorId('slide'),
			rId: '',
			slideNumber: slides.value.length + 1,
			elements: [],
			layoutPath,
			...(layoutName ? { layoutName } : {}),
		} as unknown as PptxSlide;
		const next = slides.value.slice();
		next.splice(insertAt, 0, draft);
		slides.value = next;
		activeSlideIndex.value = insertAt;
		const placed = slides.value[insertAt] ?? draft;
		const h = handler.value;
		if (!h) {
			return;
		}
		const updated = await h
			.applyLayoutToSlide(insertAt, layoutPath, slides.value.slice())
			.catch(() => null);
		// The new slide is found by id below, not at `insertAt`: a collaborator's
		// change meanwhile rebuilds every slide object and can shift its index.
		if (!updated || updated.id !== draft.id) {
			return;
		}
		const elements = templateElementsBySlideId
			? await h.getTemplateElementsForSlide(updated.id).catch(() => [])
			: undefined;
		// An edit made to the new slide while its layout loaded stays; it takes only the artwork.
		const { slides: merged, completion } = placeInsertedLayout(slides.value, placed, updated);
		if (completion === 'none') {
			return;
		}
		if (completion === 'replace') {
			slides.value = merged;
		}
		if (templateElementsBySlideId) {
			templateElementsBySlideId.value = {
				...templateElementsBySlideId.value,
				[updated.id]: elements ?? [],
			};
		}
	}

	return { loadLayoutPreviews, applyLayoutToActiveSlide, insertSlideFromLayout };
}
