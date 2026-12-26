/**
 * Keep Slides Updated: what a slide show keeps when a version that others stored comes in, and what
 * the presenter is told about one that waits. `show-gate` decides when one comes in; it is loaded
 * with the live changes.
 *
 * @module render/show-updates
 */
import type { PptxSlide } from 'ooxml-core/pptx';

/** The slide show that runs in the viewer now. */
export interface LiveSlideShow {
	/** The Keep Slides Updated setting of this show. */
	readonly isKeptUpdated: boolean;
	/**
	 * No transition or animation runs, nothing is being drawn or zoomed, and no slide is loading. A
	 * version is only shown at such a moment, whoever asks for it.
	 */
	readonly isAtRest: boolean;
	/** The `id` of the slide on screen; undefined on the black slide at the end. */
	readonly slideId: string | undefined;
	/** A video or a sound of the slide plays. */
	readonly isPlaying: boolean;
}

/** The effects of a slide, to compare. */
export const timingOf = (slide: PptxSlide): string =>
	JSON.stringify([slide.nativeAnimations, slide.animations, slide.rawTiming]);

/**
 * Whether the slide on screen only got other content while its effects stayed the same: the show
 * then goes on at the step it is at, instead of starting the slide over.
 */
export function continuesPlayback(
	before: PptxSlide | null | undefined,
	now: PptxSlide | null | undefined,
): boolean {
	return !!before && !!now && before.id === now.id && timingOf(before) === timingOf(now);
}

/** Whether the time until the show moves on by itself goes on, too. */
export function continuesAutoAdvance(
	before: PptxSlide | null | undefined,
	now: PptxSlide | null | undefined,
): boolean {
	return (
		continuesPlayback(before, now) &&
		JSON.stringify(before?.transition) === JSON.stringify(now?.transition)
	);
}

const CONTINUES = { playback: continuesPlayback, autoAdvance: continuesAutoAdvance };

/**
 * For a reactive scope that starts something with the slide: answers whether that slide only got
 * other content since the last call, so that it goes on. `settings` are the other values that the
 * scope starts it with; it also starts over when nothing of the slide changed.
 */
export function slideContinuity(
	what: keyof typeof CONTINUES,
): (slide: PptxSlide | null | undefined, ...settings: unknown[]) => boolean {
	let last: { slide: PptxSlide | null | undefined; settings: unknown[] } | undefined;
	return (slide, ...settings) => {
		const old = last;
		last = { slide, settings };
		return (
			old !== undefined &&
			old.slide !== slide &&
			settings.every((value, index) => value === old.settings[index]) &&
			CONTINUES[what](old.slide, slide)
		);
	};
}

/**
 * What the presenter is told about a version that waits: that it can be shown now, or only after
 * the show. Undefined while none waits.
 */
export function showUpdateNotice(state: {
	readonly status?: { readonly waiting: boolean };
	readonly canUpdateShow?: boolean;
}): 'canUpdate' | 'afterShow' | undefined {
	if (!state.status?.waiting) return undefined;
	return state.canUpdateShow ? 'canUpdate' : 'afterShow';
}

/**
 * Properties that something else than those commands brings, such as an undo step or a version that
 * others stored, with captions as they are set now: only the presenter turns the microphone on.
 */
export function keepCaptions<T extends { showSubtitles?: boolean | undefined }>(
	next: T,
	current: { showSubtitles?: boolean | undefined },
): T {
	const isOn = current.showSubtitles === true;
	return (next.showSubtitles === true) === isOn ? next : { ...next, showSubtitles: isOn };
}
