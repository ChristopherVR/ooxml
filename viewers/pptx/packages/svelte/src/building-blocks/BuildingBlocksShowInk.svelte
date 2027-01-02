<script lang="ts">
	/**
	 * The ink of a show on the canvas block: the black or white screen, the show toolbar with the
	 * pen, and the question about the ink once the show has ended. The drawing layer itself lies
	 * over the slide (`PresentationAnnotationOverlay` in `BuildingBlocksCanvas`).
	 */
	import { slideShowChrome } from 'ooxml-ui/pptx';

	import KeepAnnotationsDialog from '../viewer/components/KeepAnnotationsDialog.svelte';
	import PresentationToolbar from '../viewer/components/PresentationToolbar.svelte';
	import type { ViewerStateBag } from '../viewer/state/create-viewer-state-types';

	const { vm }: { vm: ViewerStateBag } = $props();
	const ui = $derived(vm.parityUi);
	const session = $derived(vm.presenterSession);
	const blackout = $derived(session.snapshot.blackout);

	/** One step of the show: a build first, then the slide. */
	function move(direction: 1 | -1): void {
		if (direction === 1) {
			vm.presentation.advance();
		} else if (!vm.presentation.retreat()) {
			vm.presentation.previousSlide();
		}
	}

	function close(keep: boolean): void {
		if (keep) {
			ui.annotations.keep(vm.editor);
		} else {
			ui.annotations.clear();
		}
		ui.keepAnnotationsOpen = false;
	}
</script>

{#if vm.viewer.isFullscreen}
	{#if blackout !== 'none'}
		<div class="blackout" data-pptx-blackout style:background-color={blackout}></div>
	{/if}
	{#if slideShowChrome(session.isAudience).toolbar}
		<PresentationToolbar
			annotations={ui.annotations}
			chrome={ui.showChrome}
			current={vm.viewer.current}
			total={vm.viewer.slideCount}
			presenterMode={false}
			{blackout}
			onblackoutchange={(value) => session.updateSnapshot({ blackout: value })}
			onmove={move}
			onexit={vm.onFullscreenToggle}
			popupToolbarEnabled={vm.optionsState.options.advanced.slideShowShowPopupToolbar}
			autoAdvance={vm.presentation.autoAdvanceState}
			onautoadvance={() => vm.presentation.toggleAutoAdvance()}
		/>
	{/if}
{/if}
{#if ui.keepAnnotationsOpen}
	<KeepAnnotationsDialog
		annotationCount={ui.annotations.count}
		slideCount={ui.annotations.slideCount}
		onkeep={() => close(true)}
		ondiscard={() => close(false)}
	/>
{/if}

<style>
	/* Decorative: a press on a blanked screen still advances the show, and ink goes above it. */
	.blackout {
		position: absolute;
		inset: 0;
		z-index: 75;
		pointer-events: none;
	}
</style>
