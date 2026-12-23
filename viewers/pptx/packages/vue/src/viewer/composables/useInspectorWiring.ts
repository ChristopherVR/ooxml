import {
	deferWhileComposing,
	formatLiveText,
	liveTextFormatPatch,
	motionPathFor,
	planFormatFanOut,
	setMotionPath,
} from 'ooxml-ui/pptx';
import type { LiveListSession } from 'ooxml-ui/pptx';
/**
 * useInspectorWiring: what the right-hand property inspector sees, and where
 * its patches are written back to.
 *
 * The routing here is the whole point: animations are stored on the SLIDE
 * (`slide.animations`, keyed by `elementId`), not on the element, so the
 * inspector is handed an augmented element on the way in and an `animations`
 * patch is split back out to the slide on the way out. Getting that wrong
 * silently writes an `animations` array onto the element where nothing reads it.
 *
 * The motion-path overlay reads the same slide-level animation entry, so it
 * lives here too rather than duplicating the lookup.
 */
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import type { ComputedRef, ShallowRef, Ref } from 'vue';
import { computed } from 'vue';

import { mergeElementAnimations, replaceSlideAnimations } from './animation-persistence';
import type { InspectorPreview } from './inspector-preview-context';

export interface UseInspectorWiringOptions {
	slides: ShallowRef<PptxSlide[]>;
	activeSlide: ComputedRef<PptxSlide | undefined>;
	activeSlideIndex: Ref<number>;
	selectedElements: ComputedRef<PptxElement[]>;
	pushHistory: () => void;
	updateElement: (id: string, patch: Partial<PptxElement>) => void;
	/** {@link updateElement} without an undo step (a colour drag's live shade). */
	previewElement: (id: string, patch: Partial<PptxElement>) => void;
	/**
	 * Element `id` on the active slide as the deck holds it now, group members
	 * and template elements included (the selection model's lookup).
	 */
	findActiveElement: (id: string) => PptxElement | undefined;
	/** The element whose text is being typed into, and the draft of its list editor. */
	inlineEdit?: LiveListSession & { elementId: () => string | null };
}

export interface UseInspectorWiringResult {
	/** The single selected element the inspector targets; multi-select hides it. */
	inspectorElement: ComputedRef<PptxElement | undefined>;
	/** `inspectorElement` augmented with this element's slide-level animations. */
	inspectorElementForPanels: ComputedRef<PptxElement | undefined>;
	/** Every selected element, primary first: what the Format pane formats. */
	inspectorSelection: ComputedRef<PptxElement[]>;
	onInspectorUpdate: (patch: Partial<PptxElement>) => void;
	/**
	 * The panels' live preview channel (`InspectorPreviewKey`): a frame on an
	 * element without an undo step, and the element as the deck holds it now.
	 */
	inspectorPreview: InspectorPreview;
	writeSlideAnimations: (animations: PptxSlide['animations']) => void;
	/** The selected element's motion path, when it has one. */
	selectedMotionPath: ComputedRef<string | undefined>;
	/** Commit a path retargeted by dragging its end handle on the canvas. */
	onMotionPathChange: (path: string) => void;
}

export function useInspectorWiring(options: UseInspectorWiringOptions): UseInspectorWiringResult {
	const { slides, activeSlide, activeSlideIndex, selectedElements, pushHistory } = options;

	const inspectorElement = computed<PptxElement | undefined>(() =>
		selectedElements.value.length === 1 ? selectedElements.value[0] : undefined,
	);

	// The Format pane formats the primary element of a multi-selection too.
	const inspectorElementForPanels = computed<PptxElement | undefined>(() => {
		const el = selectedElements.value[0];
		if (!el) {
			return undefined;
		}
		const animations = (activeSlide.value?.animations ?? []).filter((a) => a.elementId === el.id);
		return { ...el, animations } as unknown as PptxElement;
	});

	function writeElementAnimations(elementId: string, animations: PptxSlide['animations']): void {
		const index = activeSlideIndex.value;
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		pushHistory();
		const nextSlides = slides.value.slice();
		nextSlides[index] = mergeElementAnimations(slide, elementId, animations ?? []);
		slides.value = nextSlides;
	}

	function writeSlideAnimations(animations: PptxSlide['animations']): void {
		const index = activeSlideIndex.value;
		if (!slides.value[index]) {
			return;
		}
		pushHistory();
		slides.value = replaceSlideAnimations(slides.value, index, animations ?? []);
	}

	function onInspectorUpdate(patch: Partial<PptxElement>): void {
		const el = selectedElements.value[0];
		// The patch may carry the runs of the text being typed, so it needs that editor to be open.
		const target = () => {
			const id = selectedElements.value[0]?.id;
			return options.inlineEdit?.elementId() === id ? id : undefined;
		};
		if (deferWhileComposing(target, () => onInspectorUpdate(patch))) {
			return;
		}
		if (!el) {
			return;
		}
		// An `animations` patch belongs on the slide, not the element.
		if ('animations' in patch) {
			const { animations, ...rest } = patch as Partial<PptxElement> & {
				animations?: PptxSlide['animations'];
			};
			writeElementAnimations(el.id, animations ?? []);
			if (Object.keys(rest).length > 0) {
				options.updateElement(el.id, rest);
			}
			return;
		}
		// While the text is being typed into, the change goes over what the editor holds.
		const live =
			options.inlineEdit?.elementId() === el.id
				? formatLiveText(el, patch, options.inlineEdit)
				: // Paragraphs left for the pane are still the ones a paragraph field changes.
					liveTextFormatPatch(el, patch);
		// Empty when the paragraphs it was for are gone.
		if (!live || Object.keys(live).length === 0) {
			return;
		}
		options.updateElement(el.id, live);
		// The rest of the selection follows without a snapshot of its own, so the
		// whole edit is the one undo step the primary's write recorded.
		for (const entry of planFormatFanOut(el, patch, selectedElements.value)) {
			options.previewElement(entry.id, entry.patch);
		}
	}

	const inspectorPreview: InspectorPreview = {
		preview: (patch, id) => options.previewElement(id, patch),
		element: (id) => options.findActiveElement(id),
	};

	const selectedMotionPath = computed(() => {
		const el = inspectorElement.value;
		return el ? motionPathFor(activeSlide.value?.animations ?? [], el.id) : undefined;
	});

	function onMotionPathChange(path: string): void {
		const el = inspectorElement.value;
		if (!el) {
			return;
		}
		writeSlideAnimations(setMotionPath(activeSlide.value?.animations ?? [], el.id, path));
	}

	return {
		inspectorElement,
		inspectorElementForPanels,
		inspectorSelection: selectedElements,
		onInspectorUpdate,
		inspectorPreview,
		writeSlideAnimations,
		selectedMotionPath,
		onMotionPathChange,
	};
}
