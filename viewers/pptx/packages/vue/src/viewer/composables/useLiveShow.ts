import type { LiveDocumentController } from 'ooxml-ui/pptx';
import { onScopeDispose } from 'vue';
import type { Ref } from 'vue';

import type { UsePresentationActionExtrasResult } from './usePresentationActionExtras';
import type { UsePresentationAnnotationsResult } from './usePresentationAnnotations';
import type { UsePresentationNavigationResult } from './usePresentationNavigation';
import type { PresentationShowOrder } from './usePresentationShowOrder';
import type { usePresenterSession } from './usePresenterSession';

export interface UseLiveShowInput {
	/** Without it the show keeps the deck that it started with. */
	live: LiveDocumentController | undefined;
	overlayRef: Ref<HTMLElement | null>;
	nav: UsePresentationNavigationResult;
	/** The slides the show runs through, in its order. */
	showOrder: Pick<PresentationShowOrder, 'indexes'>;
	actions: Pick<UsePresentationActionExtrasResult, 'followSlides'>;
	annotations: UsePresentationAnnotationsResult;
	session: ReturnType<typeof usePresenterSession>;
	end: () => void;
	/** The show is over and only asks what becomes of its ink. */
	isOver: () => boolean;
}

/** Keep Slides Updated: tells the live changes of the presentation about this slide show. */
export function useLiveShow({
	live,
	overlayRef,
	nav,
	showOrder,
	actions,
	annotations,
	session,
	end: endShow,
	isOver,
}: UseLiveShowInput): void {
	const end = live?.startShow({
		stage: () => overlayRef.value,
		slideId: () => (nav.showEndScreen.value ? undefined : nav.activeSlide.value?.id),
		order: () => showOrder.indexes.value,
		end: endShow,
		isOver,
		isMoving: () => nav.transitionState.value !== null || annotations.currentStroke.value !== null,
		changing(change) {
			const { before, now, slideAt, place } = change;
			session.deckChanged(before, now);
			annotations.moveSlides(place);
			actions.followSlides(change);
			nav.follow(slideAt(nav.currentIndex.value), place);
		},
	});
	if (end) {
		onScopeDispose(end);
	}
}
