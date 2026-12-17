/**
 * presenter-mobile.ts
 *
 * Framework-agnostic geometry, labels, time formatting and ink tools for the
 * mobile-adapted presenter view (a single-column phone layout shown when the
 * speaker enters presenter/speaker view on a small screen). The desktop
 * presenter view keeps its own split-screen helpers per binding; these pure
 * helpers cover only the phone layout so React, Vue, and Angular can all share
 * one implementation.
 *
 * Pure TypeScript (no framework imports, no DOM). Each binding renders the
 * returned values into its own template / JSX.
 *
 * @module presenter-mobile
 */
import { presenterConsoleAction, presenterConsoleViewState } from './present-controls-state';
import type { PresenterConsoleViewState } from './present-controls-state';
import type { PresentationSnapshot } from './presentation-session-types';
import { presenterSlideFit } from './presenter-chrome-metrics';
import type { PresenterBox, PresenterSlideFit } from './presenter-chrome-metrics';
import { presenterPointerToolPatch } from './presenter-console';

// ---------------------------------------------------------------------------
// Next-slide thumbnail geometry
// ---------------------------------------------------------------------------

/**
 * Target on-screen width (CSS px) for the small "next slide" thumbnail in the
 * mobile presenter layout. The thumbnail is rendered by scaling the full
 * canvas down to this width; the height follows from the canvas aspect ratio.
 */
export const MOBILE_NEXT_THUMB_WIDTH = 132;

/** A scaled thumbnail box (CSS px) plus the scale factor used to derive it. */
export interface MobileThumbSize {
	/** Thumbnail width in CSS px. */
	width: number;
	/** Thumbnail height in CSS px (canvas height * scale). */
	height: number;
	/** Scale factor applied to the full canvas to reach `width`. */
	scale: number;
}

/**
 * Compute the next-slide thumbnail box for the mobile presenter, scaling a
 * `canvasWidth x canvasHeight` slide down to {@link MOBILE_NEXT_THUMB_WIDTH}.
 * Falls back to a 1:1 box of the target width when the canvas size is unknown
 * (non-positive), so callers never divide by zero or produce NaN.
 */
export function mobileNextThumbSize(
	canvasWidth: number,
	canvasHeight: number,
	targetWidth: number = MOBILE_NEXT_THUMB_WIDTH,
): MobileThumbSize {
	if (canvasWidth <= 0 || canvasHeight <= 0) {
		return { width: targetWidth, height: targetWidth, scale: 1 };
	}
	const scale = targetWidth / canvasWidth;
	return {
		width: targetWidth,
		height: canvasHeight * scale,
		scale,
	};
}

// ---------------------------------------------------------------------------
// Slide-counter labels
// ---------------------------------------------------------------------------

/**
 * Compact "3 / 12" slide-counter label for the mobile presenter header. Uses a
 * one-based current index; renders "0 / 0" when the deck is empty.
 */
export function mobileSlideCounter(currentIndex: number, total: number): string {
	if (total <= 0) {
		return '0 / 0';
	}
	return `${currentIndex + 1} / ${total}`;
}

// The phone layout deliberately owns NO first/last predicates of its own.
//
// It used to: an `isFirstSlide` / `isLastSlide` pair lived here, and all three
// phone consoles wired Next's `disabled` to `isLastSlide`. The desktop console
// answers the same question with `presenterNextDisabled` in `presenter-chrome`,
// which is always false because PowerPoint advances from the last slide to the
// end-of-show screen and then out of the show. So the same deck stranded a
// presenter on a phone and let them finish on a laptop. Both consoles now read
// `presenterPrevDisabled` / `presenterNextDisabled` from `presenter-chrome`, and
// there is no near-miss duplicate here for a fourth port to reach for.

// ---------------------------------------------------------------------------
// Elapsed-time formatting
// ---------------------------------------------------------------------------

/** Zero-pad a non-negative integer to at least two digits. */
function pad2(value: number): string {
	return String(value).padStart(2, '0');
}

/**
 * Compute the elapsed milliseconds between `startTime` (epoch ms, or null when
 * the presentation has not started) and `now`. Returns 0 when no start time is
 * set or the clock has not advanced past the start.
 */
export function mobileElapsedSince(startTime: number | null, now: number): number {
	if (startTime === null || startTime === undefined) {
		return 0;
	}
	const delta = now - startTime;
	return delta > 0 ? delta : 0;
}

/**
 * Format a millisecond duration as `MM:SS`, or `HH:MM:SS` once the elapsed
 * time reaches one hour. Sub-second values are floored; negative inputs are
 * treated as zero. Mirrors the desktop presenter `formatElapsed` so the mobile
 * timer reads identically.
 */
export function formatMobileElapsed(elapsedMs: number): string {
	const safeMs = elapsedMs > 0 ? elapsedMs : 0;
	const totalSeconds = Math.floor(safeMs / 1000);
	const hours = Math.floor(totalSeconds / 3600);
	const minutes = Math.floor((totalSeconds % 3600) / 60);
	const seconds = totalSeconds % 60;
	if (hours > 0) {
		return `${pad2(hours)}:${pad2(minutes)}:${pad2(seconds)}`;
	}
	return `${pad2(minutes)}:${pad2(seconds)}`;
}

// ---------------------------------------------------------------------------
// Ink tools
// ---------------------------------------------------------------------------

/**
 * The slots of the desktop console strip (`PRESENTER_CONSOLE_CONTROLS`) the
 * phone console shows, in strip order: the laser, pen, highlighter and eraser.
 * The phone mounts the same `pptx-ui-presenter-console` element limited to
 * these, so the tools keep the desktop's ids, icons, names and pressed state.
 * Without them a presenter on a phone could not draw or point at all, and the
 * audience display had nothing to mirror.
 */
export const MOBILE_PRESENTER_INK_CONTROLS: readonly string[] = [
	'laser',
	'pen',
	'highlighter',
	'eraser',
];

/** The phone console's ink-tool strip state for `snapshot` (pressed = armed tool). */
export function mobilePresenterInkViewState(
	snapshot: PresentationSnapshot,
): Pick<PresenterConsoleViewState, 'active' | 'disabled' | 'controls'> {
	const { active } = presenterConsoleViewState(snapshot, false);
	return {
		active: active.filter((id) => MOBILE_PRESENTER_INK_CONTROLS.includes(id)),
		disabled: [],
		controls: MOBILE_PRESENTER_INK_CONTROLS,
	};
}

/**
 * The snapshot patch a press on a phone ink tool asks for: arm the tool, or
 * disarm it when it was already armed (the desktop strip's rule). Null for an
 * id that is not one of {@link MOBILE_PRESENTER_INK_CONTROLS}.
 */
export function mobilePresenterInkRequest(
	id: string,
	snapshot: PresentationSnapshot,
): Pick<PresentationSnapshot, 'pointer'> | null {
	if (!MOBILE_PRESENTER_INK_CONTROLS.includes(id)) {
		return null;
	}
	const action = presenterConsoleAction(id, snapshot);
	return action?.kind === 'pointer' ? presenterPointerToolPatch(snapshot, action.tool) : null;
}

// ---------------------------------------------------------------------------
// Current-slide fit and the portrait / landscape layout
// ---------------------------------------------------------------------------

/** Widest the phone console draws the current slide (CSS px). */
export const MOBILE_PRESENTER_SLIDE_MAX_WIDTH = 640;

/** Padding (CSS px) around the current slide inside its black pane. */
export const MOBILE_PRESENTER_MAIN_PADDING = 12;

/**
 * Slide width (CSS px) before the pane has been measured: narrower than any
 * phone, so the first frame never runs off the screen.
 */
export const MOBILE_PRESENTER_UNMEASURED_WIDTH = 296;

/** Which way the phone console lays out: one column, or slide beside the notes. */
export type MobilePresenterOrientation = 'portrait' | 'landscape';

/**
 * Inline styles for one region of the phone console (camelCase CSS properties).
 * A type alias, not an interface, so it stays assignable to style maps with an
 * index signature (Vue's `CSSProperties` takes custom properties).
 */
export type MobilePresenterRegionStyle = {
	display?: string;
	gridTemplateColumns?: string;
	gridTemplateRows?: string;
	gridTemplateAreas?: string;
	gridArea?: string;
	minWidth?: string;
	minHeight?: string;
	overflow?: string;
	padding?: string;
};

/** Everything the phone console's layout decides, for a binding to map onto its template. */
export interface MobilePresenterLayout {
	orientation: MobilePresenterOrientation;
	/** The current slide's box and the scale that draws the canvas in it. */
	slide: PresenterSlideFit;
	root: MobilePresenterRegionStyle;
	header: MobilePresenterRegionStyle;
	tools: MobilePresenterRegionStyle;
	main: MobilePresenterRegionStyle;
	next: MobilePresenterRegionStyle;
	notes: MobilePresenterRegionStyle;
	controls: MobilePresenterRegionStyle;
}

/** Landscape when the console is wider than tall; portrait until it is measured. */
export function mobilePresenterOrientation(host: PresenterBox): MobilePresenterOrientation {
	return host.height > 0 && host.width > host.height ? 'landscape' : 'portrait';
}

/**
 * The phone console's current slide, fitted to its pane with the deck's aspect
 * ratio. `pane` is the pane's client size, padding included.
 *
 * Portrait fits the width (the column grows to the slide, and the notes take
 * what is left); landscape fits the width and the height, since the slide sits
 * beside the notes and the screen is short. The slide used to be drawn 640px
 * wide whatever the screen, so a phone cut it off at both edges. Ink points are
 * fractions of this box, so a binding sizes its capture element to it exactly.
 */
export function mobilePresenterSlideFit(
	canvas: PresenterBox,
	pane: PresenterBox,
	orientation: MobilePresenterOrientation,
): PresenterSlideFit {
	const pad = MOBILE_PRESENTER_MAIN_PADDING * 2;
	const measured = pane.width - pad;
	const width = Math.min(
		measured > 0 ? measured : MOBILE_PRESENTER_UNMEASURED_WIDTH,
		MOBILE_PRESENTER_SLIDE_MAX_WIDTH,
	);
	const height =
		orientation === 'landscape' && pane.height - pad > 0 ? pane.height - pad : Infinity;
	return presenterSlideFit(canvas, width, height);
}

/** Landscape: the tools and slide on the left, header, next, notes and controls on the right. */
const LANDSCAPE_ROOT: MobilePresenterRegionStyle = {
	display: 'grid',
	gridTemplateColumns: 'minmax(0, 3fr) minmax(0, 2fr)',
	gridTemplateRows: 'auto auto minmax(0, 1fr) auto',
	gridTemplateAreas: '"tools header" "main next" "main notes" "main controls"',
};

/**
 * The phone console's layout for a console measuring `host` whose slide pane
 * measures `pane` (client sizes, padding included). In landscape the root
 * becomes a grid and each region takes its area, free to shrink inside it; in
 * portrait the regions keep the binding's own single column.
 */
export function mobilePresenterLayout(
	canvas: PresenterBox,
	host: PresenterBox,
	pane: PresenterBox,
): MobilePresenterLayout {
	const orientation = mobilePresenterOrientation(host);
	const landscape = orientation === 'landscape';
	const region = (gridArea: string): MobilePresenterRegionStyle =>
		landscape ? { gridArea, minWidth: '0', minHeight: '0' } : {};
	return {
		orientation,
		slide: mobilePresenterSlideFit(canvas, pane, orientation),
		root: landscape ? LANDSCAPE_ROOT : {},
		header: region('header'),
		tools: region('tools'),
		main: {
			...region('main'),
			...(landscape ? { overflow: 'hidden' } : {}),
			padding: `${String(MOBILE_PRESENTER_MAIN_PADDING)}px`,
		},
		next: region('next'),
		notes: region('notes'),
		controls: region('controls'),
	};
}
