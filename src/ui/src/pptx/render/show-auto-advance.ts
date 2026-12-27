/**
 * The timed advance of a running slide show, and pausing it.
 *
 * PowerPoint's `S` key, and Pause on the show's right-click menu, hold a show
 * that advances on its slide timings; the same command resumes it (issue
 * #1146). Every binding resolves the delay itself (`resolveAutoAdvanceDelayMs`)
 * and keeps the paused flag in its own reactive state; the clock and the rules
 * live here.
 *
 * @module render/show-auto-advance
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { acceptsPresentationInput } from './audience-display';
import { resolveAutoAdvanceDelayMs } from './presentation-setup';
import { runShowTick } from './show-tick';

/** Whether the timed advance is counting down or held by the presenter. */
export type ShowAutoAdvanceState = 'running' | 'paused';

/** What decides whether the slide on screen advances by itself. */
export interface ShowAutoAdvanceContext {
	slide: PptxSlide | undefined;
	/** False when the show is set to advance manually. */
	useTimings: boolean | undefined;
	/** The black end screen is up. */
	endOfShow: boolean;
	/** The presenter paused the timed advance. */
	paused: boolean;
}

/**
 * The state the Pause / Resume command shows, or `undefined` when the slide on
 * screen has no timing to pause and the command is not offered.
 */
export function showAutoAdvanceState(
	context: ShowAutoAdvanceContext,
): ShowAutoAdvanceState | undefined {
	const { slide, useTimings, endOfShow, paused } = context;
	if (
		endOfShow ||
		// Only whether there is a time: the effects of the slide need not be looked at.
		resolveAutoAdvanceDelayMs(slide, {
			useTimings: useTimings !== false,
			showWithAnimation: false,
		}) === undefined
	) {
		return undefined;
	}
	return paused ? 'paused' : 'running';
}

/**
 * The paused flag after the Pause / Resume command. A show is paused only on a
 * slide with a timing, so a stray `S` elsewhere cannot hold a later slide
 * without anything on screen saying so. A paused show always resumes.
 */
export function toggleShowAutoAdvance(context: ShowAutoAdvanceContext): boolean {
	return !context.paused && showAutoAdvanceState(context) === 'running';
}

/** i18n key naming what the Pause / Resume command does next. */
export function showAutoAdvanceLabelKey(state: ShowAutoAdvanceState): string {
	return state === 'paused' ? 'pptx.rehearse.resume' : 'pptx.rehearse.pause';
}

/** Whether the slide a show waits for has parsed by now (`showSlideArrival`). */
export type ShowSlideArrival = () => boolean;

/**
 * Steps the show on. It answers with the slide's arrival when the next slide has not parsed yet:
 * the clock then goes on by itself as soon as the slide is there.
 */
export type ShowAutoAdvanceTick = () => ShowSlideArrival | undefined | void;

/** How often a timed show looks whether the slide it waits for is there. */
const ARRIVAL_CHECK_MS = 250;

/** The wait between two ticks on one slide that has no time for one. */
const LEAST_WAIT_MS = 50;

/** Injectable timers, so tests need no real time. */
export interface ShowAutoAdvanceTimers {
	setTimer?: ((handler: () => void, delayMs: number) => number) | undefined;
	clearTimer?: ((handle: number) => void) | undefined;
	now?: (() => number) | undefined;
}

/**
 * The one pending tick of a timed show. Pausing keeps what is left of the
 * slide's delay and resuming continues from there. A slide entered while paused
 * waits with its whole delay. An audience display never ticks: the presenter's
 * slide changes reach it, and a clock of its own would run on while the
 * presenter is paused.
 */
export class ShowAutoAdvanceTimer {
	private handle: number | undefined;
	private deadline = 0;
	/** Milliseconds left while the clock is held. */
	private remaining: number | undefined;
	private held = false;
	/** The ticks on this slide so far, and how long they waited together. */
	private steps = 0;
	private shownMs = 0;
	private readonly setTimer: (handler: () => void, delayMs: number) => number;
	private readonly clearTimer: (handle: number) => void;
	private readonly now: () => number;
	private readonly advance: ShowAutoAdvanceTick;

	constructor(advance: ShowAutoAdvanceTick, timers: ShowAutoAdvanceTimers = {}) {
		this.advance = advance;
		this.setTimer =
			timers.setTimer ?? ((handler, delayMs) => setTimeout(handler, delayMs) as unknown as number);
		this.clearTimer = timers.clearTimer ?? ((handle) => clearTimeout(handle));
		this.now = timers.now ?? (() => Date.now());
	}

	/**
	 * Adopt the delay of the slide now on screen, replacing any pending tick: a
	 * manual advance must never leave the outgoing slide's timer running, or it
	 * skips the slide the presenter just moved to. `undefined` waits for input.
	 */
	schedule(delayMs: number | undefined): void {
		this.steps = this.shownMs = 0;
		this.wait(delayMs);
	}

	/** Wait again on the same slide, after a tick that played an effect instead of leaving it. */
	goOn(delayAfter: (step: number) => number | undefined): void {
		const delayMs = delayAfter(this.steps);
		// A show of one slide without a time has nowhere to go: it must not ask again at once.
		this.wait(delayMs === 0 ? LEAST_WAIT_MS : delayMs);
	}

	private wait(delayMs: number | undefined, isResumed = false): void {
		this.stop();
		if (!isResumed) this.shownMs += delayMs ?? 0;
		this.remaining = undefined;
		if (delayMs === undefined || !acceptsPresentationInput()) {
			return;
		}
		if (this.held) {
			this.remaining = delayMs;
			return;
		}
		this.start(delayMs, () => this.tick());
	}

	/** Stop the pending tick (the tab was hidden). A paused show keeps its place. */
	cancel(): void {
		this.stop();
	}

	/** Start the slide's delay over after {@link cancel}, unless the show is paused. */
	rearm(delayMs: number | undefined): void {
		if (!this.held || this.remaining === undefined) {
			this.schedule(delayMs);
		}
	}

	/** Hold or release the clock. */
	setPaused(paused: boolean): void {
		if (paused === this.held) {
			return;
		}
		this.held = paused;
		if (paused) {
			if (this.handle !== undefined) {
				this.remaining = Math.max(0, this.deadline - this.now());
				this.stop();
			}
			return;
		}
		this.wait(this.remaining, true);
	}

	private start(delayMs: number, run: () => void): void {
		this.deadline = this.now() + delayMs;
		this.handle = this.setTimer(() => {
			this.handle = undefined;
			run();
		}, delayMs);
	}

	private tick(): void {
		this.steps += 1;
		const arrived = runShowTick(this.shownMs, this.advance);
		// A step that changed the slide has scheduled the next tick already.
		if (arrived && this.handle === undefined) {
			this.awaitSlide(arrived);
		}
	}

	/** Look again until the slide is there; pausing or leaving the slide ends this like any tick. */
	private awaitSlide(arrived: ShowSlideArrival): void {
		this.start(ARRIVAL_CHECK_MS, () => (arrived() ? this.tick() : this.awaitSlide(arrived)));
	}

	private stop(): void {
		if (this.handle !== undefined) {
			this.clearTimer(this.handle);
			this.handle = undefined;
		}
	}
}
