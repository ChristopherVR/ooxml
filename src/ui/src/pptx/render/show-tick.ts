/**
 * The tick of a timed show that runs now, for the step it takes (`resolveShowForward`).
 *
 * @module render/show-tick
 */
import type { PptxSlide } from 'ooxml-core/pptx';

let shownMs: number | undefined;

/** Takes the step of a tick that comes `ms` after its slide came up. */
export function runShowTick<T>(ms: number, step: () => T): T {
	shownMs = ms;
	try {
		return step();
	} finally {
		shownMs = undefined;
	}
}

/**
 * Whether the running tick comes before the time of `slide` is over. The ticks are spread over the
 * effects of the slide, so when somebody clicked through these there are ticks left without one.
 */
export const isShownTooShort = (slide: PptxSlide | undefined): boolean =>
	shownMs !== undefined && Math.round(shownMs) < (slide?.transition?.advanceAfterMs ?? 0);
