import type { LiveDocumentController, PresenterSessionController } from 'ooxml-ui/pptx';

import type { PresentationPlayback } from './animation';
import type { PresentationAnnotationsHost } from './presentation-annotations-host';
import { showSlideOrder } from './presenter/show-slides';
import type { Store, ViewerState } from './state';

export interface LiveShowDeps {
	live: LiveDocumentController;
	store: Store<ViewerState>;
	session: PresenterSessionController;
	playback: PresentationPlayback;
	annotations: PresentationAnnotationsHost;
	root(): HTMLElement;
	endShow(): void;
}

/**
 * Keep Slides Updated: tells the live changes of the presentation about each slide show while it
 * runs. Attach it before the renderer draws a show. The function it returns detaches it.
 */
export function attachLiveShow(deps: LiveShowDeps): () => void {
	const { live, store, session, playback, annotations } = deps;
	let end: (() => void) | undefined;
	const stop = (): void => {
		end?.();
		end = undefined;
	};
	const sync = (): void => {
		if (!store.get().presenting) {
			stop();
			return;
		}
		end ??= live.startShow({
			stage: deps.root,
			slideId() {
				const { endOfShow, slides, currentSlide } = store.get();
				return endOfShow ? undefined : slides[currentSlide]?.id;
			},
			order: () => showSlideOrder(store.get()),
			end: deps.endShow,
			isMoving: () => playback.isTransitioning() || annotations.isDrawing(),
			changing({ before, now, slideAt, place }) {
				session.deckChanged(before, now);
				annotations.moveSlides(place);
				playback.follow(slideAt(store.get().currentSlide), place);
			},
		});
	};
	const unsubscribe = store.subscribe(sync);
	sync();
	return () => {
		unsubscribe();
		stop();
	};
}
