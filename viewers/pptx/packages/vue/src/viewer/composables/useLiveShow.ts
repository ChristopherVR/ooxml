import type { LiveDocumentController } from 'ooxml-ui/pptx';
import { onScopeDispose } from 'vue';
import type { Ref } from 'vue';

import type { UsePresentationAnnotationsResult } from './usePresentationAnnotations';
import type { UsePresentationNavigationResult } from './usePresentationNavigation';
import type { usePresenterSession } from './usePresenterSession';

export interface UseLiveShowInput {
	/** Without it the show keeps the deck that it started with. */
	live: LiveDocumentController | undefined;
	overlayRef: Ref<HTMLElement | null>;
	nav: UsePresentationNavigationResult;
	annotations: UsePresentationAnnotationsResult;
	session: ReturnType<typeof usePresenterSession>;
}

/** Keep Slides Updated: tells the live changes of the presentation about this slide show. */
export function useLiveShow({
	live,
	overlayRef,
	nav,
	annotations,
	session,
}: UseLiveShowInput): void {
	const end = live?.startShow({
		stage: () => overlayRef.value,
		slideId: () => (nav.showEndScreen.value ? undefined : nav.activeSlide.value?.id),
		isMoving: () => nav.transitionState.value !== null || annotations.currentStroke.value !== null,
		changing({ before, now, slideAt, place }) {
			session.deckChanged(before, now);
			annotations.moveSlides(place);
			nav.follow(slideAt(nav.currentIndex.value));
		},
	});
	if (end) {
		onScopeDispose(end);
	}
}
