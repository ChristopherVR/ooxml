import {
	resolveAutoAdvanceDelayMs,
	resolveTransitionDurationMs,
	showAutoAdvanceState,
	ShowAutoAdvanceTimer,
	slideContinuity,
	toggleShowAutoAdvance,
} from 'ooxml-ui/pptx';
import type { ShowAutoAdvanceContext, ShowAutoAdvanceState, ShowSlideArrival } from 'ooxml-ui/pptx';
/**
 * PowerPoint's "Advance slide: After <n>" timing (`p:transition/@advTm`) for a
 * running slide show.
 *
 * A slide authored `advClick="0" advTm="…"` ("on mouse click" OFF, "after N"
 * ON) is advanced ONLY by this timer: `isSwipeAdvanceBlocked` correctly
 * swallows every click and tap on it. Honouring that gate without arming the
 * timer strands the entire show on such a slide with no response to any input,
 * which reads as a slide show that does nothing at all rather than as one stuck
 * slide.
 *
 * The delay comes from the shared `resolveAutoAdvanceDelayMs`, so the vanilla
 * binding advances a deck at exactly the moment every other binding does.
 */
import type { PptxPresentationProperties, PptxSlide } from 'pptx-viewer-core';

/** The slice of viewer state the scheduler reads. */
export interface AutoAdvanceState {
	slides: PptxSlide[];
	currentSlide: number;
	presenting: boolean;
	endOfShow: boolean;
	presentationProperties: PptxPresentationProperties;
}

export interface AutoAdvanceDeps {
	/** Read the live viewer state. */
	getState: () => AutoAdvanceState;
	/** Subscribe to viewer-state changes; returns an unsubscribe function. */
	subscribe: (listener: () => void) => () => void;
	/**
	 * Step the show on, exactly as the on-screen next button does. Answers with the arrival of the
	 * next slide when it has not parsed yet: the show then goes on once it has.
	 */
	next: () => ShowSlideArrival | undefined | void;
	/** The Pause / Resume command's state changed (`undefined`: not offered on this slide). */
	onStateChange?: (state: ShowAutoAdvanceState | undefined) => void;
	/** Injectable timers so tests do not need real time. */
	setTimer?: (handler: () => void, delayMs: number) => number;
	clearTimer?: (handle: number) => void;
}

/**
 * Resolve the delay before the show advances itself, or `undefined` when the
 * current slide waits for input. Nothing is scheduled outside a running show,
 * on the end-of-show screen, or when the deck is set to advance manually.
 */
export function resolveShowAutoAdvanceMs(state: AutoAdvanceState, step = 0): number | undefined {
	if (!state.presenting || state.endOfShow) {
		return undefined;
	}
	return resolveAutoAdvanceDelayMs(state.slides[state.currentSlide], {
		useTimings: state.presentationProperties.advanceMode !== 'manual',
		showWithAnimation: state.presentationProperties.showWithAnimation,
		step,
	});
}

/** Live handle onto the armed auto-advance returned by {@link attachAutoAdvance}. */
export interface AutoAdvanceHandle {
	/**
	 * Cancel the pending tick without unsubscribing. Used by the presentation
	 * visibility handler while the tab is hidden: the deck must not run on
	 * unseen. Store-driven re-arming only kicks back in when something that
	 * affects the schedule actually changes, so a plain cancel stays cancelled.
	 */
	cancel: () => void;
	/** Re-arm the CURRENT slide's full delay from scratch (tab visible again). */
	rearm: () => void;
	/** The Pause / Resume command's state, `undefined` when the slide has no timing to pause. */
	state: () => ShowAutoAdvanceState | undefined;
	/** Pause a timed slide, or resume a paused show (PowerPoint's `S`). */
	toggle: () => void;
	/** Cancel any pending timer and unsubscribe from the store. */
	detach: () => void;
}

/**
 * Arm the timed auto-advance and keep it in sync with the store. Returns a
 * handle exposing cancel / re-arm (for the visibility pause) and detach.
 */
export function attachAutoAdvance(deps: AutoAdvanceDeps): AutoAdvanceHandle {
	let paused = false;

	const timer = new ShowAutoAdvanceTimer(
		() => {
			const before = deps.getState().currentSlide;
			const arrival = deps.next();
			if (!arrival && deps.getState().currentSlide === before) {
				// The tick revealed an animation build instead of changing slides.
				// Keep the clock running, or a slide whose only way forward is its
				// own timing would stall here for ever.
				timer.goOn((step) => resolveShowAutoAdvanceMs(deps.getState(), step));
			}
			return arrival;
		},
		{ setTimer: deps.setTimer, clearTimer: deps.clearTimer },
	);

	const arm = (onEntry = false): void => {
		const state = deps.getState();
		const after = resolveShowAutoAdvanceMs(state);
		// PowerPoint counts After from the end of the slide's own transition. Arming at the
		// start of a 0s timer cut every timed slide's entry transition short.
		const entryMs = onEntry
			? resolveTransitionDurationMs(state.slides[state.currentSlide]?.transition)
			: 0;
		timer.schedule(after === undefined ? undefined : after + entryMs);
	};

	const context = (): ShowAutoAdvanceContext => {
		const state = deps.getState();
		return {
			slide: state.slides[state.currentSlide],
			useTimings: state.presentationProperties.advanceMode !== 'manual',
			endOfShow: state.endOfShow,
			paused,
		};
	};
	const currentState = (): ShowAutoAdvanceState | undefined =>
		deps.getState().presenting ? showAutoAdvanceState(context()) : undefined;

	// The store notifies on every patch (hover, zoom, dirty flags). Re-arming on
	// each of those would restart a short timing before it ever elapsed, so only
	// a change that actually affects the schedule re-arms it.
	const signature = (): string => {
		const state = deps.getState();
		return [
			state.presenting,
			state.endOfShow,
			state.currentSlide,
			state.presentationProperties.advanceMode ?? '',
			state.slides[state.currentSlide]?.transition?.advanceAfterMs ?? '',
		].join('|');
	};
	let lastSignature = '';
	let lastSlide: PptxSlide | undefined;
	const goesOn = slideContinuity('autoAdvance');

	const sync = (): void => {
		const next = signature();
		const { slides, currentSlide, presenting, endOfShow, presentationProperties } = deps.getState();
		const slide = slides[currentSlide];
		const isSame = next === lastSignature && (!presenting || slide === lastSlide);
		if (isSame) {
			return;
		}
		lastSignature = next;
		lastSlide = slide;
		// The live changes gave the slide other content or another place: its time goes on.
		if (goesOn(slide, presenting, endOfShow, presentationProperties.advanceMode)) {
			return;
		}
		// A pause lasts across slides, but never into the next show.
		if (!deps.getState().presenting) {
			paused = false;
			timer.setPaused(false);
		}
		arm(true);
		deps.onStateChange?.(currentState());
	};

	const detachStore = deps.subscribe(sync);
	sync();

	return {
		cancel: () => timer.cancel(),
		rearm: () => timer.rearm(resolveShowAutoAdvanceMs(deps.getState())),
		state: currentState,
		toggle: () => {
			paused = toggleShowAutoAdvance(context());
			timer.setPaused(paused);
			deps.onStateChange?.(currentState());
		},
		detach: () => {
			timer.cancel();
			detachStore();
		},
	};
}
