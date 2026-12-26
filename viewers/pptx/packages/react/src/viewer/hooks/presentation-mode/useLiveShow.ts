import { continuesPlayback } from 'ooxml-ui/pptx';
import type { LiveDocumentController, ShowDeckChange } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { useLayoutEffect, useRef } from 'react';

import type { UsePresentationAnnotationsResult } from '../usePresentationAnnotations';
import type { UsePresentationModeResult } from './types';

export interface UseLiveShowInput {
	/** Without it the show keeps the deck that it started with. */
	controller: LiveDocumentController | undefined;
	isPresenting: boolean;
	slides: PptxSlide[];
	containerRef: React.RefObject<HTMLElement | null>;
	presentation: UsePresentationModeResult;
	annotations: UsePresentationAnnotationsResult;
}

/** Keep Slides Updated: tells the live changes of the presentation about the running slide show. */
export function useLiveShow(input: UseLiveShowInput): void {
	const latest = useRef(input);
	latest.current = input;
	/** The slide on screen starts over: it is another one, or it has other effects. */
	const restarts = useRef(false);
	const { controller, isPresenting, slides } = input;

	useLayoutEffect(() => {
		if (!controller || !isPresenting) {
			return;
		}
		return controller.startShow({
			stage: () => latest.current.containerRef.current,
			slideId: () => {
				const { presentation, slides: shown } = latest.current;
				return presentation.endOfShowVisible
					? undefined
					: shown[presentation.presentationSlideIndex]?.id;
			},
			isMoving: () =>
				latest.current.presentation.transitionOverlay !== null ||
				latest.current.annotations.currentStroke !== null,
			changing: ({ before, now, slideAt, place }: ShowDeckChange) => {
				const { presentation, annotations } = latest.current;
				const index = presentation.presentationSlideIndex;
				presentation.audienceDeckChanged(before, now);
				annotations.moveSlides(place);
				restarts.current = !continuesPlayback(before[index], now[slideAt(index)]);
			},
		});
	}, [controller, isPresenting]);

	// Before the slide is painted, as on every other slide change.
	useLayoutEffect(() => {
		if (!restarts.current) {
			return;
		}
		restarts.current = false;
		const { presentation } = latest.current;
		presentation.runPresentationEntranceAnimations(presentation.presentationSlideIndex);
	}, [slides]);
}
