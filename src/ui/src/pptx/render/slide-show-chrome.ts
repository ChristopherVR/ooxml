/**
 * `slide-show-chrome`: which parts of a running show's chrome a tab draws and
 * which of its own input it acts on, decided once for every binding.
 *
 * A tab opened as a presenter's audience display mirrors the presenter: its
 * keyboard is already ignored (`acceptsPresentationInput`) and it can never
 * leave the show (`mayLeaveSlideShow`). Before this descriptor every binding
 * still mounted the show toolbar, the touch controls, the right-click menu and
 * an end screen that said "click to exit", none of which could do anything
 * there: a pen that drew nothing, a Next that the next presenter snapshot undid,
 * an end screen whose click left the room on the last slide (issue #1138).
 * PowerPoint's audience window shows the slides and the presenter's marks only.
 *
 * A binding calls {@link slideShowChrome} with its audience check and maps the
 * flags onto its template; it never branches on the role itself, so a new
 * affordance only needs a flag here to reach all five bindings.
 *
 * @module render/slide-show-chrome
 */

import { isAudienceDisplayTab } from './audience-display';

/** Translation key of the end screen's caption for a tab that can leave the show. */
export const END_OF_SLIDE_SHOW_EXIT_KEY = 'pptx.presentation.endOfSlideShow';

/** Translation key of the end screen's caption for an audience display, which cannot. */
export const END_OF_SLIDE_SHOW_AUDIENCE_KEY = 'pptx.presentation.endOfSlideShowAudience';

/** Class every binding puts on its show root (and vanilla on its viewer root) in an audience display. */
export const AUDIENCE_DISPLAY_CLASS = 'pptx-audience';

/** Attribute every binding puts on the same root, present only in an audience display. */
export const AUDIENCE_DISPLAY_ATTRIBUTE = 'data-pptx-audience';

/** What a running show draws and accepts in this tab. */
export interface SlideShowChrome {
	/** The tab mirrors a presenter (an audience display). */
	readonly audience: boolean;
	/** Mount the floating show toolbar (navigation, ink tools, presenter view, end). */
	readonly toolbar: boolean;
	/** Mount the touch controls (close, edge arrows, counter). */
	readonly touchControls: boolean;
	/** Open the right-click show menu. The browser's own menu stays suppressed either way. */
	readonly contextMenu: boolean;
	/** The ink overlay captures the pointer for the pen, highlighter, eraser and laser. */
	readonly inkInput: boolean;
	/**
	 * A click, tap or swipe on the slide acts: it advances the show or runs the
	 * shape's Action Setting. An audience display only follows the presenter.
	 */
	readonly stageInput: boolean;
	/**
	 * Run the live-caption bar's own speech recognition. An audience display shows
	 * the presenter's captions from the snapshot instead of opening its microphone.
	 */
	readonly localCaptions: boolean;
	/** The end-of-show screen leaves the show on a click, and its caption says so. */
	readonly endScreenExits: boolean;
	/** Translation key of the end screen's caption. */
	readonly endScreenLabelKey: string;
	/** Class for the show root, or `null` when none applies. */
	readonly rootClass: string | null;
	/** Attributes for the show root (empty outside an audience display). */
	readonly rootAttributes: Readonly<Record<string, string>>;
}

const PRESENTER_CHROME: SlideShowChrome = Object.freeze({
	audience: false,
	toolbar: true,
	touchControls: true,
	contextMenu: true,
	inkInput: true,
	stageInput: true,
	localCaptions: true,
	endScreenExits: true,
	endScreenLabelKey: END_OF_SLIDE_SHOW_EXIT_KEY,
	rootClass: null,
	rootAttributes: Object.freeze({}),
});

const AUDIENCE_CHROME: SlideShowChrome = Object.freeze({
	audience: true,
	toolbar: false,
	touchControls: false,
	contextMenu: false,
	inkInput: false,
	stageInput: false,
	localCaptions: false,
	endScreenExits: false,
	endScreenLabelKey: END_OF_SLIDE_SHOW_AUDIENCE_KEY,
	rootClass: AUDIENCE_DISPLAY_CLASS,
	rootAttributes: Object.freeze({ [AUDIENCE_DISPLAY_ATTRIBUTE]: '' }),
});

/**
 * The show chrome for this tab. The result is one of two frozen descriptors, so
 * its identity is stable and a binding may compare or memoise it freely.
 *
 * @param isAudienceDisplay - The binding's audience check; defaults to
 *        {@link isAudienceDisplayTab} so callers with no session state can omit it.
 */
export function slideShowChrome(
	isAudienceDisplay: boolean = isAudienceDisplayTab(),
): SlideShowChrome {
	return isAudienceDisplay ? AUDIENCE_CHROME : PRESENTER_CHROME;
}
