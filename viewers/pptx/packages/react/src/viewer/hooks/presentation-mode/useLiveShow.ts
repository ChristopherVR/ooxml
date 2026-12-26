import { continuesAutoAdvance, continuesPlayback } from 'ooxml-ui/pptx';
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
	/** The slides the show runs through, in its order. */
	visibleSlideIndexes: readonly number[];
	containerRef: React.RefObject<HTMLElement | null>;
	presentation: UsePresentationModeResult;
	annotations: UsePresentationAnnotationsResult;
	endShow: () => void;
	/** The show is over and only asks what becomes of its ink. */
	isOver: () => boolean;
}

/** Keep Slides Updated: tells the live changes of the presentation about the running slide show. */
export function useLiveShow(input: UseLiveShowInput): void {
	const latest = useRef(input);
	latest.current = input;
	/** The slide on screen starts over: it is another one, or it has other effects. */
	const restarts = useRef(false);
	/** So does the time until it moves on by itself. */
	const restartsTimer = useRef(false);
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
			order: () => latest.current.visibleSlideIndexes,
			end: () => latest.current.endShow(),
			isOver: () => latest.current.isOver(),
			isMoving: () =>
				latest.current.presentation.transitionOverlay !== null ||
				latest.current.annotations.currentStroke !== null,
			changing: (change: ShowDeckChange) => {
				const { before, now, slideAt, place } = change;
				const { presentation, annotations } = latest.current;
				const index = presentation.presentationSlideIndex;
				presentation.audienceDeckChanged(before, now);
				annotations.moveSlides(place);
				presentation.followSlides(change);
				const next = now[slideAt(index)];
				restarts.current = !continuesPlayback(before[index], next);
				restartsTimer.current = !continuesAutoAdvance(before[index], next);
			},
		});
	}, [controller, isPresenting]);

	// Before the slide is painted, as on every other slide change.
	useLayoutEffect(() => {
		const { presentation } = latest.current;
		const index = presentation.presentationSlideIndex;
		if (restarts.current) {
			presentation.runPresentationEntranceAnimations(index);
		}
		if (restartsTimer.current && !presentation.endOfShowVisible) {
			presentation.scheduleAutoAdvanceForSlide(index);
		}
		restarts.current = false;
		restartsTimer.current = false;
	}, [slides]);
}
