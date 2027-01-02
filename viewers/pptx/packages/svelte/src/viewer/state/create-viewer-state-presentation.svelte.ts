import {
	asksAboutInk,
	mayLeaveSlideShow,
	playDeckSound,
	presenterKeyPatch,
	resolveAuthoredSlideRange,
	shouldLoopContinuously,
} from 'ooxml-ui/pptx';
import type { ResolvedCustomization } from 'ooxml-ui/pptx';
import { untrack } from 'svelte';

import type { Translator } from '../../i18n/translator';
import type { EditorController } from '../editor/editor-controller.svelte';
import type { EditorState } from '../editor/editor-state.svelte';
import { PresentationController, usePresentationEffects } from '../presentation';
import type { PresenterSession } from '../presentation';
import { providePresentationElementStates } from './presentation-element-states-context';
import type { PresentationLoader } from './presentation-loader.svelte';
import type { ViewerOptionsState } from './viewer-options.svelte';
import type { ViewerParityUiState } from './viewer-parity-ui.svelte';
import type { ViewerState } from './viewer-state.svelte';
import { createViewportHandlers } from './viewport-handlers';
import type { ViewportHandlers } from './viewport-handlers';

export interface PresentationClusterDeps {
	editor: EditorState;
	viewer: ViewerState;
	loader: PresentationLoader;
	parityUi: ViewerParityUiState;
	controller: EditorController;
	/** The audience-display link, driven by the B/W blackout and Ctrl+M ink keys. */
	presenterSession: PresenterSession;
	/** File > Options, read for Advanced > "End with black slide" and the Trust Center hyperlink gate. */
	optionsState: ViewerOptionsState;
	/** For the Trust Center hyperlink-confirm dialog's message. */
	t: Translator;
	getEditingActive(): boolean;
	getStageHolderEl(): HTMLDivElement | undefined;
	getRootEl(): HTMLDivElement | undefined;
	/** False when the host switched the `presentMode` feature off. */
	isPresentModeEnabled?(): boolean;
	/** Presenter View is up, in full screen or beside an audience window. */
	isPresenterView(): boolean;
	endPresenterShow(): void;
	getCustomization(): ResolvedCustomization;
	/** Whether this viewer allows the deck's linked content now (`externalContent.allowed`). */
	getLinkedContentAllowed(): boolean;
}

export interface PresentationCluster extends ViewportHandlers {
	presentation: PresentationController;
}

/**
 * Presentation-mode playback (click-stepped element animations + slide
 * transitions), the rehearse-timer effects, and the fullscreen/keyboard
 * viewport handlers. Split out of `createViewerState` to keep that file
 * under the repo's file-size budget. Named `use*`, not `build*`: it
 * registers several `$effect`s of its own (rehearse timer, annotations),
 * not just constructed objects.
 */
export function usePresentationCluster(deps: PresentationClusterDeps): PresentationCluster {
	const { editor, viewer, loader, parityUi, controller, presenterSession, optionsState, t } = deps;

	// `p:showPr/@useTimings`: "manual" turns every slide's authored advTm off.
	// Read from the EDITOR, not the loader: the loader holds the as-parsed
	// snapshot, so a change made after load (the Slide Show tab's Use Timings
	// box, or Set Up Slide Show's Advance Slides radios) would never reach
	// playback. The editor's copy is seeded from the loader's on every load.
	const getUseTimings = (): boolean => editor.presentationProperties.advanceMode !== 'manual';

	const getShowWithAnimation = () => loader.presentationProperties.showWithAnimation;

	const presentation = new PresentationController({
		getUseTimings,
		getSlides: () => editor.renderedSlides,
		getCurrentIndex: () => viewer.current,
		navigate: (index) => viewer.goTo(index),
		getShowWithAnimation,
		// Read from the EDITOR (Set Up Slide Show / File > Options commits there),
		// not the loader's as-parsed snapshot, so a mid-session change reaches a
		// show already running. Mirrors `getUseTimings` below.
		getLoopContinuously: () => shouldLoopContinuously(editor.presentationProperties),
		// Past the last slide the controller raises the black end screen; a further
		// forward input (or a click on it) ends the show, like PowerPoint.
		exit: () => {
			// Never in an audience display: it has no editor to fall back to.
			if (mayLeaveSlideShow()) {
				if (deps.isPresenterView()) {
					deps.endPresenterShow();
				}
				viewer.isFullscreen = false;
			}
		},
		getFrameRoot: () => deps.getStageHolderEl()?.querySelector('.pptx-svelte-stage') ?? null,
		// Lets the animation controller resolve a `p:anim` formula that needs the
		// animated shape's real box (Grow And Turn's `-#ppt_w/2` fly-in) and a
		// scheme-colour ramp stop instead of falling back.
		getCanvasSize: () => loader.canvasSize,
		getThemeColorMap: () => editor.themeColorMap,
		// File > Options > Advanced > "End with black slide". Off means the show
		// exits straight to the editor instead of raising the black end screen.
		getEndWithBlackSlide: () => optionsState.options.advanced.slideShowEndWithBlackSlide,
		// File > Options > Advanced > "Show a mosaic effect for Pixelate
		// transitions". Off (the default) matches PowerPoint's own
		// instant-swap behaviour for `p:animEffect/@filter="pixelate"`.
		getPixelateMosaicAnimation: () => optionsState.options.advanced.pixelateMosaicAnimation,
		// Slide Show > Custom Shows: restrict playback to the selected show's
		// members. Resolved fresh on every read so a show edited (or deleted) mid
		// session is honoured without re-creating the controller.
		getActiveCustomShow: () =>
			parityUi.activeCustomShowId
				? (editor.customShows.find(({ id }) => id === parityUi.activeCustomShowId) ?? null)
				: null,
		// Wave-4 B7: `ppaction://customshow?id=<id>[&return=true]` reads and
		// switches the SAME `parityUi.activeCustomShowId` the radio-button UI
		// (Slide Show > Custom Shows) drives, so an on-slide action and the menu
		// agree about which show is "active".
		getCustomShows: () => editor.customShows,
		getActiveCustomShowId: () => parityUi.activeCustomShowId,
		setActiveCustomShowId: (id) => {
			parityUi.activeCustomShowId = id;
		},
		// `p:showPr/p:sldRg`: the deck is authored to open into slides
		// `fromIndex..toIndex` rather than the whole deck. Read from the loader's
		// as-parsed snapshot (there is no UI to edit this range yet, unlike the
		// custom-show selection above), resolved fresh on every read.
		getAuthoredRange: () =>
			resolveAuthoredSlideRange(loader.presentationProperties, editor.renderedSlides.length),
		// Trust Center > "Confirm before opening external hyperlinks": gates an
		// on-slide Action Setting's `openUrl` intent the same way a text-run
		// hyperlink click already is (`TextRunBase.svelte`).
		confirmUrl: (url: string) => optionsState.confirmHyperlink(url, t),
		// Play an effect or hyperlink sound: an archive path through the loader's
		// pre-resolved Blob/data URLs, a linked sound only once this viewer allows
		// linked content.
		onPlayActionSound: (soundPath: string) => {
			playDeckSound(
				soundPath,
				{ mediaUrls: loader.mediaDataUrls, linkedContent: deps.getLinkedContentAllowed() },
				{ overlap: true },
			);
		},
	});
	// Publish the per-element native-animation state map so the chart / SmartArt /
	// connector / shape renderers can reveal staged builds and relinquish animated
	// fill / stroke (mirrors Vue's `providePresentationElementStates`).
	providePresentationElementStates(() => presentation.elementStates);
	usePresentationEffects({
		controller: presentation,
		getPresenting: () => viewer.isFullscreen,
		getCurrentIndex: () => viewer.current,
		getActiveSlide: () => editor.renderedSlides[viewer.current],
		getStageRoot: () => deps.getStageHolderEl()?.querySelector('.pptx-svelte-stage') ?? null,
		getUseTimings,
		getShowWithAnimation,
	});

	// The control of the show that opened Presenter View goes away; the keys need the focus in the
	// viewer.
	$effect(() => {
		if (deps.isPresenterView() && viewer.isFullscreen) {
			deps.getRootEl()?.focus();
		}
	});

	let wasPresenting = false;
	$effect(() => {
		const presenting = viewer.isFullscreen;
		if (wasPresenting && !presenting && parityUi.annotations.count > 0) {
			// File > Options > Advanced > "Prompt to keep ink annotations when exiting": off discards
			// the ink with no dialog, and so does a deck that is read-only and could not keep it.
			const asks = asksAboutInk({
				hasInk: true,
				prompt: optionsState.options.advanced.slideShowPromptKeepInkAnnotations,
				canEdit: untrack(() => editor.editable),
			});
			if (asks) {
				parityUi.keepAnnotationsOpen = true;
			} else {
				parityUi.annotations.clear();
			}
		}
		if (wasPresenting !== presenting) {
			untrack(() => parityUi.rehearse.showChanged(presenting, viewer.current));
		}
		wasPresenting = presenting;
	});
	$effect(() => {
		parityUi.rehearse.move(viewer.current);
		parityUi.annotations.controller.setSlide(viewer.current);
	});

	// `onEndShow` re-enters the toggle these handlers themselves expose; the
	// closure only runs on a key press, long after this assignment completes.
	const handlers: ViewportHandlers = createViewportHandlers({
		getRootEl: deps.getRootEl,
		viewer,
		controller,
		getEditingActive: deps.getEditingActive,
		isPresentModeEnabled: deps.isPresentModeEnabled,
		presentation,
		isPresenterView: deps.isPresenterView,
		onEndShow: () =>
			deps.isPresenterView() ? deps.endPresenterShow() : handlers.onFullscreenToggle(),
		// F5 / the ribbon's "From Beginning": same two calls `ViewerChrome`'s
		// `onfrombeginning` makes, so the key and the button agree.
		onStartFromBeginning: () => {
			presentation.firstSlide();
			handlers.onFullscreenToggle();
		},
		// Shift+F5 / the ribbon's "From Current Slide": `onFullscreenToggle` alone
		// already resolves the show's actual entry slide (wave-4 B1), same as the
		// ribbon button.
		onStartFromCurrent: () => handlers.onFullscreenToggle(),
		presenterKey: (key) => {
			const patch = deps.isPresenterView()
				? presenterKeyPatch(key, presenterSession.snapshot, viewer.current)
				: undefined;
			if (patch) {
				presenterSession.updateSnapshot(patch);
			}
			return patch !== undefined;
		},
		setPointerTool: (tool) => {
			parityUi.annotations.tool = tool;
		},
		eraseAnnotations: () => parityUi.annotations.clearSlide(),
		toggleInkMarkup: () =>
			presenterSession.updateSnapshot({
				inkMarkupVisible: presenterSession.snapshot.inkMarkupVisible === false,
			}),
		toggleBlank: (value) =>
			presenterSession.updateSnapshot({
				blackout: presenterSession.snapshot.blackout === value ? 'none' : value,
			}),
		// PowerPoint's bare `J`. The same setting the ribbon's Subtitles command
		// writes, so the key and the menu entry cannot disagree.
		toggleSubtitles: () => editor.presentationMetadata.toggleCaptions(deps.getCustomization()),
		// PowerPoint's Ctrl+H. Drives the toolbar's own fade flag, the one
		// auto-hide writes, so the shortcut and the countdown cannot disagree.
		toggleChrome: () => parityUi.showChrome.toggleVisible(),
		// PowerPoint's Ctrl+S ("See All Slides"), laid over the show: the point of
		// the shortcut is reaching a backup slide WITHOUT leaving the show, so it
		// must not be a door into presenter view.
		showAllSlides: () => {
			parityUi.allSlidesOpen = true;
		},
	});

	return { presentation, ...handlers };
}
