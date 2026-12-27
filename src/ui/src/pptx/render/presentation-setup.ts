import type { PptxSlide } from 'ooxml-core/pptx';

import { PresentationAnimationController } from './presentation-animation-controller';
import { isRecordingShow } from './recording-show';

export interface PresentationLoopInput {
	loopContinuously?: boolean;
	showType?: string;
}

export function shouldLoopContinuously(input: PresentationLoopInput): boolean {
	return Boolean(input.loopContinuously) || input.showType === 'kiosk';
}

/**
 * PowerPoint's "On Mouse Click" advance gate. An on-slide click / tap / swipe
 * advances the show only when the current slide's transition allows it: a slide
 * whose transition sets `advanceOnClick` to false is advanced solely by timings
 * or by explicit navigation (keyboard, on-screen next/prev buttons). An
 * undefined flag defaults to allowed, preserving the historical
 * click-to-advance behaviour. Somebody who records a narration always turns the
 * page: the timings of that show are the ones being made.
 *
 * Only the click / tap / swipe advance may consult this. Keyboard, on-screen
 * next/prev buttons and timed auto-advance must never be gated by it.
 */
export function isClickAdvanceAllowed(slide: PptxSlide | undefined): boolean {
	return slide?.transition?.advanceOnClick !== false || isRecordingShow();
}

/**
 * PowerPoint's "After: <n>" timed advance (`p:transition/@advTm`, milliseconds).
 *
 * Returns the delay a slide show must wait before stepping to the next slide on
 * its own, or `undefined` when the slide waits for input instead. Timings are
 * honoured unless the show is explicitly set to manual advance
 * (`PptxPresentationProperties.advanceMode === 'manual'`, surfaced here as
 * `useTimings: false`); an unset flag keeps them, matching PowerPoint's default
 * "Using timings, if present". A show that is being recorded has none.
 *
 * The time is that of the whole slide, as in PowerPoint: the effects that would wait for a click are
 * spread evenly over what the effects themselves leave of it, and a slide whose effects need longer
 * stays until they are over. So a binding waits again after each of these effects, `step` counts
 * them, and `isShownTooShort` holds a slide whose effects somebody clicked through.
 *
 * This pairs with {@link isClickAdvanceAllowed}: a slide authored with
 * `advClick="0" advTm="…"` is advanced ONLY by this timer, so a binding that
 * honours the click gate without also running the timer leaves the show
 * permanently stuck on that slide with no visible response to input.
 */
export function resolveAutoAdvanceDelayMs(
	slide: PptxSlide | undefined,
	options?: { useTimings?: boolean; showWithAnimation?: boolean | undefined; step?: number },
): number | undefined {
	if (options?.useTimings === false || isRecordingShow()) {
		return undefined;
	}
	const advanceAfterMs = slide?.transition?.advanceAfterMs;
	if (
		typeof advanceAfterMs !== 'number' ||
		!Number.isFinite(advanceAfterMs) ||
		advanceAfterMs < 0
	) {
		return undefined;
	}
	const hasEffects = slide?.nativeAnimations?.length || slide?.animations?.length;
	if (!hasEffects || options?.showWithAnimation === false) return advanceAfterMs;
	const spans = PresentationAnimationController.fromSlide(slide).stepDurations;
	const rest = advanceAfterMs - spans.reduce((sum, span) => sum + span, 0);
	return (spans[options?.step ?? 0] ?? 0) + Math.max(0, rest) / spans.length;
}

/**
 * Click targets that own their own click during a running show and must never
 * also step the slide on: hyperlinks and action buttons (PowerPoint follows the
 * link instead of advancing), media transport, form controls, and anything
 * inside a dialog. `[data-pptx-action]` is the attribute every binding stamps
 * on an element carrying an on-click action. `[data-pptx-anim-trigger]` (see
 * `PRESENTATION_ANIM_TRIGGER_ATTRIBUTE`) is the animation playback pass's
 * marker for a shape whose click plays its own animation sequence  -  the show
 * must not advance under it either.
 */
export const PRESENTATION_INERT_CLICK_SELECTOR =
	'a, button, input, select, textarea, video, audio, [data-pptx-action], [data-pptx-anim-trigger], [role="dialog"]';

/**
 * A media element only owns its click while it exposes native transport: with
 * no controls there is nothing on it to click, so it is as inert as any other
 * picture. This matters for a full-bleed background video, which covers the
 * ENTIRE slide: treating it as interactive would swallow every click on that
 * slide and leave the presenter unable to advance at all.
 */
function isInertMedia(node: Element): boolean {
	return (
		(node.tagName === 'VIDEO' || node.tagName === 'AUDIO') && !(node as HTMLMediaElement).controls
	);
}

/**
 * Whether a click on `target` is PowerPoint's "On Mouse Click" advance rather
 * than an interaction with live slide content or show chrome.
 *
 * Only decides whether the click *reaches* the advance; whether the advance is
 * then allowed is {@link isClickAdvanceAllowed}'s job.
 */
export function isPresentationAdvanceClick(target: unknown): boolean {
	if (typeof Element === 'undefined' || !(target instanceof Element)) {
		return false;
	}
	for (let node: Element | null = target; node !== null; node = node.parentElement) {
		if (isInertMedia(node)) {
			continue;
		}
		if (node.matches(PRESENTATION_INERT_CLICK_SELECTOR)) {
			return false;
		}
	}
	return true;
}

export function applyRehearsalTimings(
	slides: readonly PptxSlide[],
	timings: Readonly<Record<number, number>>,
): PptxSlide[] {
	return slides.map((slide, index) => {
		const advanceAfterMs = timings[index];
		if (typeof advanceAfterMs !== 'number') {
			return slide;
		}
		return {
			...slide,
			transition: {
				...slide.transition,
				type: slide.transition?.type ?? 'none',
				advanceAfterMs,
			},
		};
	});
}

export interface EntranceAnimationEntry {
	entrance?: boolean;
	order?: number;
	elementId: string;
	delayMs?: number;
	[key: string]: unknown;
}

export function sortEntranceAnimations<T extends EntranceAnimationEntry>(
	animations: readonly T[],
): T[] {
	return [...animations]
		.filter(({ entrance }) => Boolean(entrance))
		.sort(
			(left, right) =>
				(left.order ?? Number.MAX_SAFE_INTEGER) - (right.order ?? Number.MAX_SAFE_INTEGER),
		);
}

export function computeEntranceAnimationDelay(
	delayMs: number | undefined,
	animationIndex: number,
): number {
	return Math.max(0, delayMs || 0) + animationIndex * 60;
}
