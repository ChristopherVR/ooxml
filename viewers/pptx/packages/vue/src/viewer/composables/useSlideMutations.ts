import {
	applyMotionPathPreset,
	mergeSlidePatch,
	notesSlideIndex,
	runDeckCommand,
} from 'ooxml-ui/pptx';
import type { AnimationApplyGroup, ProgressiveDeckController } from 'ooxml-ui/pptx';
import type {
	PptxAnimationPreset,
	PptxElement,
	PptxElementAnimation,
	PptxSlide,
	PptxSlideTransition,
	TextSegment,
} from 'pptx-viewer-core';
import type { ComputedRef, Ref } from 'vue';

import { commitSlides } from './commit-slides';
import { applyAnimationPreset, removeElementAnimation } from './element-animation';

export interface UseSlideMutationsInput {
	slides: Ref<PptxSlide[]>;
	activeSlideIndex: Ref<number>;
	activeSlide: ComputedRef<PptxSlide | undefined>;
	pushHistory: () => void;
	selectedElements: ComputedRef<PptxElement[]>;
	/** The deck on screen when it opened before all of it had parsed: Apply To All waits for it. */
	progressiveDeck?: () => ProgressiveDeckController | null;
	/** Whether the deck may be changed, asked when a waiting command runs. */
	canEdit?: () => boolean;
	/** The name of Apply To All, shown while it waits. */
	applyToAllLabel?: () => string;
	/** The host's `notes-update` event: called with the new notes text after the edit lands. */
	onNotesChanged?: (notes: string) => void;
}

/**
 * useSlideMutations: history-tracked mutations that live on the slide rather
 * than an element (speaker notes, hidden flag, transition, background patch,
 * per-slide animation list). Each rebuilds a fresh `slides` array after
 * snapshotting history. Extracted verbatim from `PowerPointViewer.vue`.
 */
export function useSlideMutations(input: UseSlideMutationsInput) {
	const { slides, activeSlideIndex, activeSlide, pushHistory, selectedElements } = input;

	const commit = (next: PptxSlide[]): boolean => commitSlides(slides, next, pushHistory);

	function onNotesUpdate(notes: string, segments?: TextSegment[], target?: number | string): void {
		const index = notesSlideIndex(slides.value, target, activeSlideIndex.value);
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		// Segments carry the formatting; an empty list means plain or cleared notes.
		nextSlides[index] = {
			...slide,
			notes,
			...(segments === undefined
				? {}
				: { notesSegments: segments.length > 0 ? segments : undefined }),
		};
		if (commit(nextSlides)) {
			input.onNotesChanged?.(notes);
		}
	}

	/** The objects on one slide's notes page, as View > Notes Page left them. */
	function onNotesShapesUpdate(index: number, notesShapes: PptxElement[]): void {
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		nextSlides[index] = { ...slide, notesShapes };
		commit(nextSlides);
	}

	/** Toggle the hidden flag on the slide at `index` (from the rail context menu). */
	function toggleSlideHidden(index: number): void {
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		nextSlides[index] = { ...slide, hidden: !slide.hidden };
		commit(nextSlides);
	}

	/** Apply a transition (or clear it) on the active slide, from the SlideInspector. */
	function applySlideTransition(transition: PptxSlideTransition | undefined): void {
		const index = activeSlideIndex.value;
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		nextSlides[index] = { ...slide, transition };
		commit(nextSlides);
	}

	/** Merge a partial patch (e.g. background colour/image) into the active slide. */
	function applySlideBackgroundPatch(patch: Partial<PptxSlide>): void {
		const index = activeSlideIndex.value;
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		nextSlides[index] = mergeSlidePatch(slide, patch);
		commit(nextSlides);
	}

	/** Merge a partial transition patch into the active slide (Transitions ribbon). */
	function onTransitionChange(updates: Partial<PptxSlideTransition>): void {
		const current = (activeSlide.value?.transition ?? {}) as PptxSlideTransition;
		applySlideTransition({ ...current, ...updates });
	}

	/** Copy the active slide's transition onto every slide (Apply To All). */
	function onApplyTransitionToAll(): void {
		const transition = activeSlide.value?.transition;
		runDeckCommand(
			input.progressiveDeck?.(),
			'transitions.timing.applyToAll',
			input.applyToAllLabel?.() ?? '',
			() => {
				if (input.canEdit?.() === false) {
					return false;
				}
				commit(slides.value.map((slide) => ({ ...slide, transition })));
			},
		);
	}

	/** Replace the active slide's animation list (history-aware). */
	function writeActiveSlideAnimations(
		animations: PptxElementAnimation[],
		timing?: Pick<PptxSlide, 'rawTiming' | 'nativeAnimations'>,
	): void {
		const index = activeSlideIndex.value;
		const slide = slides.value[index];
		if (!slide) {
			return;
		}
		const nextSlides = slides.value.slice();
		nextSlides[index] = { ...slide, animations, ...timing };
		commit(nextSlides);
	}

	/**
	 * Apply an animation to the selected element (Animations tab).
	 *
	 * The `motionPath` bucket is not a preset name but a catalogue id whose path
	 * geometry is what gets stored on the entry, so it takes its own branch
	 * rather than being cast into `PptxAnimationPreset`.
	 */
	function onAddAnimation(preset: string, group: AnimationApplyGroup): void {
		const el = selectedElements.value[0];
		const slide = activeSlide.value;
		if (!el || !slide) {
			return;
		}
		const current = slide.animations ?? [];
		writeActiveSlideAnimations(
			group === 'motionPath'
				? applyMotionPathPreset(current, el.id, preset)
				: applyAnimationPreset(current, el.id, group, preset as PptxAnimationPreset),
		);
	}

	/** Remove the selected element's animation entry (Animations tab). */
	function onRemoveAnimation(): void {
		const el = selectedElements.value[0];
		const slide = activeSlide.value;
		if (!el || !slide) {
			return;
		}
		writeActiveSlideAnimations(removeElementAnimation(slide.animations ?? [], el.id));
	}

	return {
		onNotesUpdate,
		onNotesShapesUpdate,
		toggleSlideHidden,
		applySlideTransition,
		applySlideBackgroundPatch,
		onTransitionChange,
		onApplyTransitionToAll,
		onAddAnimation,
		onRemoveAnimation,
		writeActiveSlideAnimations,
	};
}
