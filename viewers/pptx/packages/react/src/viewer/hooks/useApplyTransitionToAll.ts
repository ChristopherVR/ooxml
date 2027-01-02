import { runDeckCommand } from 'ooxml-ui/pptx';
import type { ProgressiveDeckController } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxSlideTransition } from 'pptx-viewer-core';
import { useCallback, useRef } from 'react';

interface UseApplyTransitionToAllInput {
	/** The transition of the active slide. */
	transition: PptxSlideTransition | undefined;
	canEdit: boolean;
	updateSlides: (updater: (slides: PptxSlide[]) => PptxSlide[]) => void;
	markDirty: () => void;
	/** The deck on screen when it opened before all of it had parsed. */
	progressiveDeckRef: { readonly current: ProgressiveDeckController | null };
	/** The command's name, shown while it waits. */
	label: string;
}

/**
 * Transitions > Apply To All: one edit that gives every slide the active slide's transition. While
 * a long deck still parses it waits, and then gives every slide the transition it was pressed with.
 */
export function useApplyTransitionToAll(input: UseApplyTransitionToAllInput): () => void {
	// A waiting command runs renders later: with the edit rights and operations of that time.
	const latest = useRef(input);
	latest.current = input;
	return useCallback(() => {
		const { transition, progressiveDeckRef, label } = latest.current;
		if (!transition) {
			return;
		}
		runDeckCommand(progressiveDeckRef.current, 'transitions.timing.applyToAll', label, () => {
			const { canEdit, updateSlides, markDirty } = latest.current;
			if (!canEdit) {
				return false;
			}
			updateSlides((slides) => slides.map((slide) => ({ ...slide, transition })));
			markDirty();
		});
	}, []);
}
