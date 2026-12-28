<script lang="ts">
	/**
	 * PresentationOverlays: everything that floats above the stage while a show
	 * runs, plus the presenter view. Split out of `PowerPointViewer.svelte` to
	 * keep that file under the repo's file-size budget; it owns no state of its
	 * own, only the mapping from the viewer's composition bag onto each overlay.
	 *
	 * The blackout and caption layers are mirrored FROM the presenter's
	 * snapshot, so they render on an audience display as well as on the
	 * presenter's own screen, which is why they are not gated on fullscreen.
	 * They cover the whole display; the mirrored ink and laser are placed by
	 * fraction of the slide and live in the slide box (`SlideOverlays`).
	 */
	import {
		areCaptionsOn,
		presenterConsoleStyleAttr,
		resolveAuthoredSlideRange,
		slideShowChrome,
	} from 'ooxml-ui/pptx';
	import type { PresentationContextMenuActionId } from 'ooxml-ui/pptx';
	import { untrack } from 'svelte';

	import type { ViewerStateBag } from '../state/create-viewer-state-types';
	import { useMobileViewport } from '../state/mobile-viewport.svelte';
	import { useViewerCustomization } from '../state/viewer-customization.svelte';
	import MobilePresenterView from './MobilePresenterView.svelte';
	import PresentationContextMenu from './PresentationContextMenu.svelte';
	import PresentationEndScreen from './PresentationEndScreen.svelte';
	import PresentationSubtitleBar from './PresentationSubtitleBar.svelte';
	import PresentationToolbar from './PresentationToolbar.svelte';
	import PresentationTouchControls from './PresentationTouchControls.svelte';
	import PresenterSlideNavigator from './PresenterSlideNavigator.svelte';
	import PresenterView from './PresenterView.svelte';
	import RunProgramNotices from './RunProgramNotices.svelte';

	const { vm }: { vm: ViewerStateBag } = $props();

	// Stable controller references (the bag is built once and never reassigned).
	// svelte-ignore state_referenced_locally
	const { loader, viewer, editor, presentation, presenterSession, parityUi, optionsState } = vm;

	/**
	 * What the show draws in this tab (shared with every binding): an audience
	 * display mirrors the presenter, so it mounts no show toolbar, touch controls
	 * or menu, and its end screen does not offer to exit (issue #1138).
	 */
	const showChrome = slideShowChrome(presenterSession.isAudience);

	/**
	 * On a phone the single-column presenter replaces the split-screen console,
	 * by the viewport rule React, Vue and Angular switch on. The split-screen
	 * rail keeps a 260px minimum, which left the current slide about 150px wide.
	 */
	const viewport = useMobileViewport();
	const customization = useViewerCustomization();
	/**
	 * Live captions. An audience display never listens, and Presenter View on a
	 * phone has neither a place for them nor an audience window.
	 */
	const captionsOn = $derived(
		showChrome.localCaptions &&
			(viewer.isFullscreen || vm.presenterMode) &&
			areCaptionsOn(editor.presentationProperties, customization.resolved) &&
			!(vm.presenterMode && viewport.isMobile),
	);
	const isCaptioningAudience = $derived(captionsOn && vm.presenterMode);
	$effect(() => {
		if (!isCaptioningAudience) return;
		untrack(() => presenterSession.updateSnapshot({ subtitlesVisible: true, caption: '' }));
		return () => presenterSession.updateSnapshot({ subtitlesVisible: false, caption: '' });
	});
	const activeCustomShow = $derived(
		parityUi.activeCustomShowId
			? (editor.customShows.find(({ id }) => id === parityUi.activeCustomShowId) ?? null)
			: null,
	);

	/**
	 * Step the show. Forward runs the click-stepped animation build first and
	 * only then changes slide; backward asks the controller to rewind a build
	 * before falling back to the previous slide.
	 *
	 * EVERY navigation surface goes through here (the show toolbar, the touch
	 * controls and the presenter console), which is the point: the console used
	 * to move with `viewer.goTo(viewer.current + direction)`, bypassing the show
	 * order entirely. Its next-slide PREVIEW correctly skipped a hidden slide
	 * (shared `nextPresentedSlide`) but the Next button then landed on that very
	 * slide, so the room saw a slide the author had hidden and the preview had
	 * promised something else. `presentation.advance()` /
	 * `presentation.previousSlide()` both resolve the show order, so all three
	 * surfaces now agree with the preview and with the keyboard.
	 */
	function move(direction: 1 | -1): void {
		if (direction === 1) {
			presentation.advance();
		} else if (!presentation.retreat()) {
			presentation.previousSlide();
		}
	}
	/**
	 * `p:showPr/p:sldRg`: the deck's authored slide-range restriction, passed to
	 * `nextPresentedSlide` (via `PresenterView` -> `PresenterNotesRail`) so the
	 * rail's next-slide preview never names a slide outside the authored range
	 * (wave-4 B1). Same source as the show controller's own
	 * `getAuthoredRange`, so the console and the running show agree.
	 */
	const authoredRange = $derived(
		resolveAuthoredSlideRange(loader.presentationProperties, editor.renderedSlides.length),
	);

	/** Route a chosen right-click-menu action onto this overlay's own handlers. */
	function onContextMenuAction(id: PresentationContextMenuActionId): void {
		switch (id) {
			case 'next':
				move(1);
				break;
			case 'previous':
				move(-1);
				break;
			case 'seeAllSlides':
				parityUi.allSlidesOpen = true;
				break;
			case 'presenterView':
				vm.presenterMode = !vm.presenterMode;
				break;
			case 'pointerArrow':
				parityUi.annotations.tool = 'none';
				break;
			case 'pointerPen':
				parityUi.annotations.tool = 'pen';
				break;
			case 'pointerHighlighter':
				parityUi.annotations.tool = 'highlighter';
				break;
			case 'pointerLaser':
				parityUi.annotations.tool = 'laser';
				break;
			case 'eraseInk':
				parityUi.annotations.clearSlide();
				break;
			case 'blankBlack':
				setBlankScreen('black');
				break;
			case 'blankWhite':
				setBlankScreen('white');
				break;
			case 'autoAdvance':
				presentation.toggleAutoAdvance();
				break;
			case 'endShow':
				vm.onFullscreenToggle();
				break;
		}
	}

	/** Set (or clear) the whole-screen blank, mirroring the keyboard B/W shortcuts. */
	function setBlankScreen(value: 'black' | 'white'): void {
		const current = presenterSession.snapshot.blackout;
		presenterSession.updateSnapshot({ blackout: current === value ? 'none' : value });
	}
</script>

{#if viewer.isFullscreen && showChrome.toolbar && !vm.presenterMode}
	<!-- Not over the presenter console, which has its own navigation and End. -->
	<PresentationTouchControls
		current={viewer.current}
		total={viewer.slideCount}
		onprev={() => move(-1)}
		onnext={() => move(1)}
		onexit={vm.onFullscreenToggle}
	/>
	<PresentationToolbar
		annotations={parityUi.annotations}
		chrome={parityUi.showChrome}
		current={viewer.current}
		total={viewer.slideCount}
		presenterMode={vm.presenterMode}
		blackout={presenterSession.snapshot.blackout}
		onblackoutchange={(value) => presenterSession.updateSnapshot({ blackout: value })}
		onmove={move}
		onpresenterview={() => (vm.presenterMode = !vm.presenterMode)}
		onexit={vm.onFullscreenToggle}
		popupToolbarEnabled={optionsState.options.advanced.slideShowShowPopupToolbar}
		autoAdvance={presentation.autoAdvanceState}
		onautoadvance={() => presentation.toggleAutoAdvance()}
	/>
{/if}
<!-- Black "End of slide show" screen: the show has run past its last slide.
     It MUST be visible - while it is up the next input either goes nowhere
     (backward) or ends the show (forward), so a deck that kept painting the
     last slide looked stuck and then exited with no warning. -->
<!--
	PowerPoint's "See All Slides" (Ctrl+S during a show). The navigator's own
	metrics are CSS custom properties the presenter console normally supplies, so
	the wrapper carries them here: without it the grid collapses to one column and
	loses its stacking level.
-->
{#if viewer.isFullscreen && parityUi.allSlidesOpen}
	<div class="pptx-svelte-show-navigator" style={presenterConsoleStyleAttr()}>
		<PresenterSlideNavigator
			slides={vm.packageDisplaySlides ?? editor.renderedSlides}
			current={viewer.current}
			canvasSize={loader.canvasSize}
			mediaDataUrls={loader.mediaDataUrls}
			onselect={(index) => {
				viewer.goTo(index);
				parityUi.allSlidesOpen = false;
			}}
			onclose={() => (parityUi.allSlidesOpen = false)}
		/>
	</div>
{/if}
{#if (viewer.isFullscreen || vm.presenterMode) && presentation.endOfShowVisible}
	<PresentationEndScreen
		labelKey={showChrome.endScreenLabelKey}
		onexit={showChrome.endScreenExits ? () => presentation.advance() : undefined}
	/>
{/if}
{#if viewer.isFullscreen}
	<RunProgramNotices
		notices={presentation.runProgramNotices}
		ondismiss={(id) => presentation.dismissRunProgramNotice(id)}
	/>
{/if}
{#if viewer.isFullscreen && showChrome.contextMenu && parityUi.presentationContextMenu}
	<PresentationContextMenu
		x={parityUi.presentationContextMenu.x}
		y={parityUi.presentationContextMenu.y}
		capabilities={{
			seeAllSlides: true,
			presenterView: true,
			pointerTools: true,
			eraseInk: true,
			blankBlack: true,
			blankWhite: true,
			autoAdvance: presentation.autoAdvanceState,
		}}
		onaction={onContextMenuAction}
		onclose={() => (parityUi.presentationContextMenu = null)}
	/>
{/if}
{#if presenterSession.snapshot.blackout !== 'none'}
	<div
		class="presenter-blackout"
		data-pptx-blackout
		style:background-color={presenterSession.snapshot.blackout}
	></div>
{/if}
<PresentationSubtitleBar
	enabled={captionsOn}
	isPresenterView={vm.presenterMode}
	oncaption={(caption) => {
		if (vm.presenterMode) presenterSession.updateSnapshot({ caption });
	}}
/>
{#if
	showChrome.audience &&
	presenterSession.snapshot.subtitlesVisible &&
	presenterSession.snapshot.caption
}
	<div class="presenter-caption">{presenterSession.snapshot.caption}</div>
{/if}
{#if vm.presenterMode && viewport.isMobile}
	<MobilePresenterView
		slides={vm.packageDisplaySlides ?? editor.renderedSlides}
		current={viewer.current}
		canvasSize={loader.canvasSize}
		mediaDataUrls={loader.mediaDataUrls}
		timer={presenterSession.timer}
		{activeCustomShow}
		{authoredRange}
		onmove={move}
		onexit={vm.endPresenterShow}
		snapshot={presenterSession.snapshot}
		onupdate={(patch) => presenterSession.updateSnapshot(patch)}
	/>
{:else if vm.presenterMode}
	<PresenterView
		slides={vm.packageDisplaySlides ?? editor.renderedSlides}
		current={viewer.current}
		canvasSize={loader.canvasSize}
		mediaDataUrls={loader.mediaDataUrls}
		timer={presenterSession.timer}
		audienceOpen={presenterSession.audienceOpen}
		{activeCustomShow}
		{authoredRange}
		onmove={move}
		onaudience={vm.togglePresenterAudience}
		onswap={() => void presenterSession.swapDisplays()}
		onexit={vm.endPresenterShow}
		snapshot={presenterSession.snapshot}
		onupdate={(patch) => presenterSession.updateSnapshot(patch)}
		onnavigate={(index) => viewer.goTo(index)}
		oncaptions={() => editor.presentationMetadata.toggleCaptions(customization.resolved)}
	/>
{/if}

<style>
	.pptx-svelte-show-navigator {
		position: absolute;
		inset: 0;
		z-index: 120;
	}

	.presenter-blackout {
		position: absolute;
		inset: 0;
		z-index: 75;
		/* Decorative sheet only, exactly like React's: PowerPoint still advances
		   the show when the presenter clicks a blanked screen, and the ink
		   overlay (raised above this while blanked) must keep receiving the
		   presses that draw on the "blackboard". */
		pointer-events: none;
	}

	.presenter-caption {
		position: absolute;
		z-index: 77;
		left: 10%;
		right: 10%;
		bottom: 32px;
		padding: 12px 24px;
		border-radius: 8px;
		background: #000c;
		color: #fff;
		text-align: center;
		font-size: 20px;
		pointer-events: none;
	}
</style>
