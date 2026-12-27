import {
	continuesAutoAdvance,
	resolveAutoAdvanceDelayMs,
	resolveTransitionDurationMs,
	showAutoAdvanceState,
	ShowAutoAdvanceTimer,
	toggleShowAutoAdvance,
} from 'ooxml-ui/pptx';
import type { ShowAutoAdvanceContext, ShowAutoAdvanceState, ShowSlideArrival } from 'ooxml-ui/pptx';
/**
 * useSlideAutoAdvance - PowerPoint's "Advance slide: After <n>" timing.
 *
 * A slide authored `<p:transition advClick="0" advTm="…"/>` ("on mouse click"
 * OFF, "after N" ON) is advanced ONLY by this timer: the click gate correctly
 * swallows every click on it. A binding that honours the gate without arming
 * the timer therefore strands the whole show on that slide with no visible
 * response to any input, which reads as a slide show that does nothing at all
 * rather than as one stuck slide.
 *
 * The delay itself comes from the shared `resolveAutoAdvanceDelayMs`, so every
 * binding agrees on when a deck advances by itself.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import { computed, onBeforeUnmount, ref, toValue, watch } from 'vue';
import type { ComputedRef, MaybeRefOrGetter } from 'vue';

export interface SlideAutoAdvanceInput {
	/** The slide the show currently displays. */
	slide: MaybeRefOrGetter<PptxSlide | undefined>;
	/**
	 * Whether authored timings run at all. False is PowerPoint's "Advance
	 * slides: Manually" (`PptxPresentationProperties.advanceMode === 'manual'`).
	 */
	useTimings: MaybeRefOrGetter<boolean>;
	/** False when the show runs without its animations. */
	showWithAnimation?: MaybeRefOrGetter<boolean | undefined>;
	/**
	 * Nothing is scheduled while this is true: the end-of-show screen must not
	 * tick itself forward and close the show behind the presenter's back.
	 */
	suspended: MaybeRefOrGetter<boolean>;
	/** Where the show currently is, used to detect a tick the slide absorbed. */
	position: MaybeRefOrGetter<number>;
	/**
	 * Step the show on, exactly as the toolbar's next button does. Answers with the arrival of the
	 * next slide when it has not parsed yet: the show then goes on once it has.
	 */
	advance: () => ShowSlideArrival | undefined | void;
}

export interface SlideAutoAdvanceResult {
	/** Cancel any pending auto-advance (exposed for tests and manual teardown). */
	cancel: () => void;
	/**
	 * Re-arm the timer for the CURRENT slide from scratch. Used when the tab
	 * becomes visible again after a hide cancelled the pending advance: the show
	 * must not step forward while nobody can see it, but the slide's authored
	 * timing starts over once it is back on screen.
	 */
	rearm: () => void;
	/** The Pause / Resume command's state, `undefined` when the slide has no timing to pause. */
	state: ComputedRef<ShowAutoAdvanceState | undefined>;
	/** Pause a timed slide, or resume a paused show (PowerPoint's `S`). */
	toggle: () => void;
}

export function useSlideAutoAdvance(input: SlideAutoAdvanceInput): SlideAutoAdvanceResult {
	const paused = ref(false);
	const context = (): ShowAutoAdvanceContext => ({
		slide: toValue(input.slide),
		useTimings: toValue(input.useTimings),
		endOfShow: toValue(input.suspended),
		paused: paused.value,
	});

	const timer = new ShowAutoAdvanceTimer(() => {
		const before = toValue(input.position);
		const arrival = input.advance();
		if (!arrival && toValue(input.position) === before) {
			// The tick revealed an animation build instead of changing slides.
			// Keep the clock running, or a slide whose only exit is its timing
			// would stall here for ever.
			timer.goOn(authoredDelayMs);
		}
		return arrival;
	});

	function authoredDelayMs(step = 0): number | undefined {
		return toValue(input.suspended)
			? undefined
			: resolveAutoAdvanceDelayMs(toValue(input.slide), {
					useTimings: toValue(input.useTimings),
					showWithAnimation: toValue(input.showWithAnimation),
					step,
				});
	}

	function arm(onEntry = false): void {
		const after = authoredDelayMs();
		// PowerPoint counts After from the end of the slide's own transition; arming at the
		// start of a 0s timer cut every timed slide's entry transition short.
		const entryMs = onEntry ? resolveTransitionDurationMs(toValue(input.slide)?.transition) : 0;
		timer.schedule(after === undefined ? undefined : after + entryMs);
	}

	watch(
		() => [toValue(input.slide), toValue(input.useTimings), toValue(input.suspended)] as const,
		(now, old) => {
			const goesOn =
				old && now[1] === old[1] && now[2] === old[2] && continuesAutoAdvance(old[0], now[0]);
			if (!goesOn) {
				arm(true);
			}
		},
		{ immediate: true },
	);

	const cancel = (): void => timer.cancel();
	onBeforeUnmount(cancel);

	return {
		cancel,
		rearm: () => timer.rearm(authoredDelayMs()),
		state: computed(() => showAutoAdvanceState(context())),
		toggle: () => {
			paused.value = toggleShowAutoAdvance(context());
			timer.setPaused(paused.value);
		},
	};
}
