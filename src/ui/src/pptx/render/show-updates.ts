/**
 * Keep Slides Updated: whether a version that others stored may be shown while a slide show runs.
 *
 * Kept updated, a show takes every version as soon as nothing moves on screen, except one that
 * would disturb the slide the audience is looking at: that one waits until the presenter leaves the
 * slide. Not kept updated, everything waits until the presenter asks for it or the show ends.
 *
 * @module render/show-updates
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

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

/** What a version does to the slide on screen. */
export interface ShownSlideChange {
	readonly isRemoved: boolean;
	readonly isChanged: boolean;
	/** Its effects or its timing: the step it is at would mean something else. */
	readonly hasOtherAnimations: boolean;
}

export type ShowUpdateDecision =
	| 'apply'
	/** Until the presenter asks for it or the show ends. */
	| 'hold'
	/** Until the slide on screen is left. */
	| 'wait'
	/** Until nothing moves. */
	| 'later';

interface DeckSlides {
	readonly slides: readonly PptxSlide[];
	readonly templates: Readonly<Record<string, readonly PptxElement[]>>;
	readonly canvasSize?: { readonly width: number; readonly height: number } | undefined;
}

const timingOf = (slide: PptxSlide): string =>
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

/** `now` keeps the objects of `before` that the version left alone. */
export function shownSlideChange(
	id: string | undefined,
	before: DeckSlides,
	now: DeckSlides,
): ShownSlideChange {
	const old = before.slides.find((slide) => slide.id === id);
	const slide = now.slides.find((next) => next.id === id);
	if (id === undefined || !old)
		return { isRemoved: false, isChanged: false, hasOtherAnimations: false };
	if (!slide) return { isRemoved: true, isChanged: true, hasOtherAnimations: true };
	return {
		isRemoved: false,
		isChanged:
			slide !== old ||
			before.templates[id] !== now.templates[id] ||
			before.canvasSize?.width !== now.canvasSize?.width ||
			before.canvasSize?.height !== now.canvasSize?.height,
		hasOtherAnimations: slide !== old && timingOf(slide) !== timingOf(old),
	};
}

export function decideShowUpdate(
	show: LiveSlideShow,
	change: ShownSlideChange,
	/** The presenter asked for the version. */
	isAsked: boolean,
): ShowUpdateDecision {
	if (!show.isAtRest) return 'later';
	if (isAsked) return 'apply';
	if (!show.isKeptUpdated) return 'hold';
	const disturbs =
		change.isRemoved || change.hasOtherAnimations || (change.isChanged && show.isPlaying);
	return disturbs ? 'wait' : 'apply';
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

/** Not a failure: nothing is told, and the version is asked for again. */
const notDuringShow = (): Error =>
	Object.assign(new Error('The slide show goes on without the new version'), { code: 'busy' });

/** Until the slide show ends, whatever slide it is at. */
const WHOLE_SHOW = Symbol('show');

/** Lets versions through while a slide show runs, and always while none does. */
export interface ShowGate {
	/** Nothing may change now, not even when it is asked for. */
	isMoving(): boolean;
	/** Nothing is asked for or saved: it would have to wait. */
	isHeld(): boolean;
	/** Only the end of the show can bring the version that waits. */
	isBlocked(): boolean;
	/** Throws unless the version may be shown at this moment. */
	admit(change: (slideId: string | undefined) => ShownSlideChange, isAsked: boolean): void;
	/** For a version that is no change of the open deck: throws while a slide show runs. */
	admitReopening(): void;
	/** A version is on screen. */
	shown(): void;
}

export function createShowGate(getShow: () => LiveSlideShow | undefined): ShowGate {
	/** What the version that others stored waits for: that slide to be left, or the end. */
	let waitsFor: { slideId: string | typeof WHOLE_SHOW | undefined } | undefined;
	const running = (): LiveSlideShow | undefined => {
		const show = getShow();
		const isOver =
			!show || (waitsFor && waitsFor.slideId !== WHOLE_SHOW && waitsFor.slideId !== show.slideId);
		if (isOver) waitsFor = undefined;
		return show;
	};
	return {
		isMoving: () => running()?.isAtRest === false,
		isHeld() {
			const show = running();
			return !!show && (!show.isKeptUpdated || waitsFor !== undefined);
		},
		isBlocked: () => !!running() && waitsFor?.slideId === WHOLE_SHOW,
		admit(change, isAsked) {
			const show = running();
			if (!show) return;
			const decision = decideShowUpdate(show, change(show.slideId), isAsked);
			if (decision === 'apply') return;
			if (decision === 'wait') waitsFor = { slideId: show.slideId };
			throw notDuringShow();
		},
		admitReopening() {
			if (!running()) return;
			waitsFor = { slideId: WHOLE_SHOW };
			throw notDuringShow();
		},
		shown() {
			waitsFor = undefined;
		},
	};
}
