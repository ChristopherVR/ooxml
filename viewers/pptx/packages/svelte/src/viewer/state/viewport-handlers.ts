import type { PresentationKeyAction, PresentationPointerTool } from 'ooxml-ui/pptx';
import {
	acceptsPresentationInput,
	createPresentationKeyBuffer,
	createWheelStepBuffer,
	eventOwnsSpaceKey,
	isEditorTextInputTarget,
	isKeyOwnedByControl,
	mapPresentationKey,
	mapPresentationWheel,
	mapSlideShowStartKey,
	mayLeaveSlideShow,
	takePresenterControlKey,
	fillsScreen,
} from 'ooxml-ui/pptx';

import type { EditorController } from '../editor/editor-controller.svelte';
import type { PresentationController } from '../presentation/presentation-controller.svelte';
import { enterFullscreen, exitFullscreen } from './fullscreen';
import type { ViewerState } from './viewer-state.svelte';

export interface ViewportHandlersDeps {
	getRootEl(): HTMLDivElement | undefined;
	viewer: ViewerState;
	controller: EditorController;
	getEditingActive(): boolean;
	/** Presentation-mode playback controller (drives on-click animation steps). */
	presentation: PresentationController;
	/** Presenter View is up: its show goes on after an audience window ended full screen. */
	isPresenterView?(): boolean;
	/** In Presenter View: applies a key that acts on what it has itself. True when it did. */
	presenterKey?(key: PresentationKeyAction): boolean;
	/** End the running show (Esc / `-`). */
	onEndShow?(): void;
	/** The full screen that a show needs did not come up. */
	/** Select a pointer tool (Ctrl+L / Ctrl+P / Ctrl+A / Ctrl+E). */
	setPointerTool?(tool: PresentationPointerTool): void;
	/** Erase the show's ink annotations (E). */
	eraseAnnotations?(): void;
	/** Show or hide ink markup (Ctrl+M). */
	toggleInkMarkup?(): void;
	/** Blank the screen black or white (B / W, or `.` / `,`). */
	toggleBlank?(value: 'black' | 'white'): void;
	/** Show or hide live captions (PowerPoint's bare `J`). */
	toggleSubtitles?(): void;
	/** Show or hide the running show's own chrome (Ctrl+H). */
	toggleChrome?(): void;
	/** Raise PowerPoint's "See All Slides" navigator (Ctrl+S). */
	showAllSlides?(): void;
	/** Start the show from slide 1 (F5): the ribbon's "From Beginning" button. */
	onStartFromBeginning?(): void;
	/** Start the show on the active slide (Shift+F5): the ribbon's "From Current Slide" button. */
	onStartFromCurrent?(): void;
	/** False when the host switched the `presentMode` feature off (F5 / Shift+F5 inert). */
	isPresentModeEnabled?(): boolean;
}

export interface ViewportHandlers {
	onFullscreenToggle(): void;
	onFullscreenChange(): void;
	onKeydown(event: KeyboardEvent): void;
	/** PowerPoint navigates a running show on the wheel; inert while editing. */
	onWheel(event: WheelEvent): void;
}

/**
 * Fullscreen toggle + document `fullscreenchange` sync + the root keydown
 * handler (gates slide navigation while a selection or inline edit owns the
 * keyboard, mirroring the vanilla binding). Extracted to keep
 * `PowerPointViewer.svelte` under the file-size budget.
 */
/** Digit buffer backing PowerPoint's "type a slide number, then Enter" jump. */
const keyBuffer = createPresentationKeyBuffer();

/**
 * Resolve one key against PowerPoint's slide-show map and perform it.
 */
function handleShowKey(event: KeyboardEvent, deps: ViewportHandlersDeps): void {
	// An audience display mirrors the presenter's screen. If its own keyboard
	// navigated, a stray key moved it off the presenter's slide and the next
	// snapshot yanked it back, which reads as the display refusing to advance.
	if (!acceptsPresentationInput() || takePresenterControlKey(event)) {
		return;
	}
	const mapped = mapPresentationKey(event, keyBuffer);
	if (mapped.action === 'none') {
		return;
	}
	event.preventDefault();
	if (deps.presenterKey?.(mapped)) {
		return;
	}

	switch (mapped.action) {
		case 'next':
			// An advance first steps through the current slide's element-animation
			// builds; only once they are exhausted does the slide itself advance.
			deps.presentation.advance();
			return;
		case 'previous':
			// `retreat()` owns the end screen and the replay of a slide entered
			// backward; only when it declines does the show leave the slide.
			if (!deps.presentation.retreat()) {
				// The controller owns the show order, so a hidden slide is skipped
				// going back exactly as it is going forward.
				deps.presentation.previousSlide();
			}
			return;
		case 'first':
			deps.presentation.firstSlide();
			return;
		case 'last':
			deps.presentation.lastSlide();
			return;
		case 'goto': {
			const index = mapped.slideNumber - 1;
			if (index >= 0 && index < deps.viewer.slideCount) {
				deps.viewer.goTo(index);
			}
			return;
		}
		case 'end':
			deps.onEndShow?.();
			return;
		case 'pointerTool':
			// PowerPoint's Ctrl+A "arrow" is the plain pointer: no active tool.
			deps.setPointerTool?.(mapped.tool === 'arrow' ? 'none' : mapped.tool);
			return;
		case 'eraseAnnotations':
			deps.eraseAnnotations?.();
			return;
		case 'toggleInkMarkup':
			deps.toggleInkMarkup?.();
			return;
		case 'toggleBlackScreen':
			deps.toggleBlank?.('black');
			return;
		case 'toggleWhiteScreen':
			deps.toggleBlank?.('white');
			return;
		case 'toggleAutoAdvance':
			deps.presentation.toggleAutoAdvance();
			return;
		case 'toggleSubtitles':
			deps.toggleSubtitles?.();
			return;
		case 'toggleChrome':
			deps.toggleChrome?.();
			return;
		case 'showAllSlides':
			deps.showAllSlides?.();
			return;
		default:
			return;
	}
}

export function createViewportHandlers(deps: ViewportHandlersDeps): ViewportHandlers {
	// Partial wheel charge, so one trackpad flick is one slide step.
	const wheelBuffer = createWheelStepBuffer();
	const isShowRunning = () => deps.viewer.isFullscreen || deps.isPresenterView?.() === true;
	// A show in the window, because full screen was refused: the browser has none to leave.
	let windowedShow = false;
	/** As the last `fullscreenchange` left it. */
	let didFill = false;
	return {
		onWheel(event: WheelEvent): void {
			// Only a running show navigates on the wheel; the editor lets the
			// viewport scroll natively.
			// `isFullscreen` is this binding's "a show is running" signal - the same
			// gate `onKeydown` uses below.
			if (!deps.viewer.isFullscreen || !acceptsPresentationInput()) {
				return;
			}
			const mapped = mapPresentationWheel(event, wheelBuffer);
			if (mapped.intent === 'next-slide') {
				event.preventDefault();
				deps.presentation.advance();
			} else if (mapped.intent === 'previous-slide') {
				event.preventDefault();
				if (!deps.presentation.retreat()) {
					deps.presentation.previousSlide();
				}
			}
		},
		onFullscreenToggle(): void {
			// An audience display mirrors the presenter's screen: Esc / `-` must not
			// drop it out of the show and expose the editing chrome to the room.
			if (deps.viewer.isFullscreen && !mayLeaveSlideShow()) {
				return;
			}
			const root = deps.getRootEl();
			if (deps.viewer.isFullscreen) {
				if (windowedShow) {
					windowedShow = false;
					deps.viewer.isFullscreen = false;
				} else if (fillsScreen(root, true)) {
					void exitFullscreen();
				}
				// Else Escape was pressed twice: the page has left full screen and is about to be told.
				return;
			}
			// Entering the show (every path funnels through here: the status-bar
			// button, ribbon "From Current Slide", `setMode('present')`, the mobile
			// toolbar): open on a slide the show actually includes rather than the
			// raw active slide (wave-4 B1). "From Beginning" instead calls
			// `presentation.firstSlide()` before reaching this toggle, so the active
			// slide is already the show's first slide and this is a no-op there.
			windowedShow = false;
			const entry = deps.presentation.entryIndex(deps.viewer.current);
			if (entry !== deps.viewer.current) {
				deps.viewer.goTo(entry);
			}
			if (root) {
				// Also when the host page fills the screen: it does so again after the show.
				void enterFullscreen(root).then(() => {
					windowedShow = !fillsScreen(root);
					if (!deps.viewer.isFullscreen) {
						deps.viewer.isFullscreen = true;
						root.focus();
					}
					return undefined;
				});
			}
		},
		onFullscreenChange(): void {
			// The audience tab has no transient activation to enter real fullscreen,
			// so it presents as a full-viewport show instead; leaving the browser's
			// fullscreen must not end that show.
			if (!mayLeaveSlideShow()) {
				deps.viewer.isFullscreen = true;
				deps.getRootEl()?.focus();
				return;
			}
			// A page that fills the screen, or a video on it, neither starts nor ends a show.
			const root = deps.getRootEl();
			const fills = fillsScreen(root, didFill);
			if (fills === didFill) {
				return;
			}
			didFill = fills;
			windowedShow = false;
			deps.viewer.isFullscreen = fills;
			if (fills) {
				root?.focus();
			}
		},
		onKeydown(event: KeyboardEvent): void {
			// PowerPoint starts the show with F5/Shift+F5 from ANYWHERE, including a
			// read-only viewer and with the caret sitting in a text box, so this must
			// run before the editing branch below, which gates on `getEditingActive()`
			// and swallows keys the inline editor or a text-input target owns.
			const startAction =
				deps.isPresentModeEnabled?.() === false
					? null
					: mapSlideShowStartKey(event, { isPresenting: isShowRunning() });
			if (startAction) {
				event.preventDefault();
				if (startAction === 'fromBeginning') {
					deps.onStartFromBeginning?.();
				} else {
					deps.onStartFromCurrent?.();
				}
				return;
			}
			// A context menu, drop-down list, ribbon tab row or toolbar moves through its own items:
			// ArrowDown there must not also change the slide (or nudge the selection).
			if (isKeyOwnedByControl(event)) {
				return;
			}
			if (!isShowRunning() && deps.getEditingActive()) {
				deps.controller.onKeyDown(event);
				// While a selection or inline edit owns the keyboard, arrows nudge and
				// navigation is suppressed (mirrors the vanilla binding's gating).
				if (event.defaultPrevented || deps.controller.capturesKeyboard()) {
					return;
				}
			}
			// A running show uses only its own map. An unclaimed chord must not
			// fall through to editor navigation, which looks at the key alone.
			if (isShowRunning()) {
				handleShowKey(event, deps);
				return;
			}
			// A field owns what is typed into it: Space is a space there, and the arrows, Home, End
			// and the Page keys move its caret (the editor keymap above leaves them alone already).
			if (isEditorTextInputTarget(event.target)) {
				return;
			}
			// A focused control owns Space (it toggles a checkbox in File > Options), and so does a
			// zoomed slide that took it to pan (`attachViewportNavigation` prevents its default);
			// the paging keys still reach the slide list.
			const spaceOnControl =
				event.key === ' ' && (event.defaultPrevented || eventOwnsSpaceKey(event));
			if (!spaceOnControl && deps.viewer.handleNavigationKey(event.key)) {
				event.preventDefault();
			}
		},
	};
}
