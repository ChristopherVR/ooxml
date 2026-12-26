/**
 * The slides of a running show: which ones it runs through, and where a remembered one is after
 * others added, removed or moved slides.
 *
 * @module viewer/presenter/show-slides
 */
import { resolveAuthoredSlideRange, resolveShowSlideIndexes } from 'ooxml-ui/pptx';

import type { Store, ViewerState } from '../state';

/**
 * The deck indexes a running show visits: the active custom show's membership
 * (or the whole deck), minus every slide the author hid.
 *
 * PowerPoint's "Hide Slide" keeps the slide in the deck, the thumbnail rail
 * and the sorter but skips it while presenting, so this is consulted only by
 * `next` / `prev` / Home / End and never by `goToSlide`. Custom-show
 * membership is resolved by the same shared rule, which is what makes hiding
 * win over membership: a slide pulled out of rotation stays out of every show
 * it belongs to.
 */
export function showSlideOrder(state: ViewerState): number[] {
	const active = state.activeCustomShowId
		? state.customShows.find(({ id }) => id === state.activeCustomShowId)
		: undefined;
	// `p:showPr/p:sldRg`: an authored deck asking to present only slides
	// `st`..`end` (Set Up Slide Show > "Show slides" > "From"/"To"). No custom
	// show active overrides it (see `resolveAuthoredSlideRange`'s own docs).
	const authoredRange = resolveAuthoredSlideRange(
		state.presentationProperties,
		state.slides.length,
	);
	return resolveShowSlideIndexes(state.slides, active, authoredRange);
}

/** Where the slide at `index` of `previous` is in `state`; `undefined` when it is gone. */
export function movedSlideIndex(
	index: number,
	previous: Pick<ViewerState, 'slides'>,
	state: Pick<ViewerState, 'slides'>,
): number | undefined {
	const id = previous.slides[index]?.id;
	const at = state.slides.findIndex((slide) => slide.id === id);
	return at < 0 ? undefined : at;
}

/** The slide the audience saw right before the one on screen, whatever brought them there. */
export function trackLastPresentedSlide(store: Store<ViewerState>): {
	get(): number | null;
	dispose(): void;
} {
	let last: number | null = null;
	const dispose = store.subscribe((state, previous) => {
		if (state.slides !== previous.slides) {
			// The slides changed, not the slide on screen, although its index may be another.
			last = last === null ? null : (movedSlideIndex(last, previous, state) ?? null);
		} else if (state.presenting && state.currentSlide !== previous.currentSlide) {
			last = previous.currentSlide;
		}
		if (previous.presenting && !state.presenting) {
			last = null;
		}
	});
	return { get: () => last, dispose };
}
