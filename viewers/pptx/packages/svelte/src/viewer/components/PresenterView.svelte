<script lang="ts">
	/**
	 * PresenterView: PowerPoint's presenter console.
	 *
	 * A thin composition layer over four sub-components (strip, stage, rail,
	 * navigator), which is what keeps this file inside the repo's 300-line
	 * budget; it owns only the console's own state (clock, timer, notes font
	 * size, navigator visibility) and the dispatch from a shared control id onto
	 * the snapshot patch it produces.
	 *
	 * The strip's inventory and the console's measurements come from
	 * `pptx-viewer-shared`. Measurements arrive as CSS custom properties on the
	 * root's inline style attribute, because a Svelte scoped style block is
	 * compiled ahead of time and cannot read a TypeScript value; every descendant
	 * then inherits them. This is the same seam `PresentationToolbar.svelte`
	 * already uses for `presentToolbarStyleAttr()`.
	 *
	 * The timer belongs to the presenter session, so it outlives this console;
	 * Pause and Reset are snapshot patches the session applies to it.
	 */
	import type { PptxSlide } from 'pptx-viewer-core';
	import {
		clampPresenterZoom,
		formatElapsed,
		NOTES_FONT_SIZE_DEFAULT,
		presenterConsoleStyleAttr,
		presenterElapsed,
		presenterPaneAdvancesOnClick,
		PRESENTER_RAIL_LABEL_KEYS,
		presenterTimerProgress,
		stepPresenterZoom,
	} from 'ooxml-ui/pptx';
	import type {
		AuthoredSlideRange,
		CanvasSize,
		PresentationSnapshot,
		PresenterTimerState,
		ShowOrderCustomShow,
	} from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import { isPresenterPointerTool } from './presenter-console-strip';
	import PresenterConsoleStrip from './PresenterConsoleStrip.svelte';
	import PresenterNotesRail from './PresenterNotesRail.svelte';
	import PresenterSlideNavigator from './PresenterSlideNavigator.svelte';
	import PresenterStage from './PresenterStage.svelte';

	const {
		slides,
		current,
		canvasSize,
		mediaDataUrls,
		timer,
		audienceOpen,
		activeCustomShow,
		authoredRange,
		onmove,
		onaudience,
		onswap,
		onexit,
		snapshot,
		onupdate,
		onnavigate,
		oncaptions,
	}: {
		slides: PptxSlide[];
		current: number;
		canvasSize: CanvasSize;
		mediaDataUrls: Map<string, string>;
		timer: PresenterTimerState;
		audienceOpen: boolean;
		/** The custom show playback is restricted to; drives the next-slide preview. */
		activeCustomShow?: ShowOrderCustomShow | null;
		/** `p:showPr/p:sldRg`; drives the next-slide preview alongside `activeCustomShow`. */
		authoredRange?: AuthoredSlideRange | null;
		/** Step the SHOW, so hidden slides are skipped (the host owns show order). */
		onmove: (direction: -1 | 1) => void;
		onaudience: () => void;
		/** Move the console to the audience screen and vice versa. */
		onswap: () => void;
		onexit: () => void;
		snapshot: PresentationSnapshot;
		onupdate: (patch: Partial<PresentationSnapshot>) => void;
		onnavigate: (index: number) => void;
		/** Live captions on or off. */
		oncaptions: () => void;
	} = $props();

	const t = useTranslator();
	const metricVars = presenterConsoleStyleAttr();

	let now = $state(Date.now());
	let notesSize = $state(NOTES_FONT_SIZE_DEFAULT);
	let showSlides = $state(false);

	$effect(() => {
		const tick = setInterval(() => (now = Date.now()), 1000);
		return () => clearInterval(tick);
	});

	const elapsed = $derived(presenterElapsed(timer, now));
	const progress = $derived(presenterTimerProgress(elapsed));

	// An armed drawing tool owns the pointer, so the current-slide pane must stop
	// advancing on click while one is active or it jumps the deck out from under
	// the stroke.
	const paneAdvances = $derived(presenterPaneAdvancesOnClick(snapshot.pointer?.tool));

	function setNotesSize(size: number): void {
		notesSize = size;
	}

	function closeNavigator(): void {
		showSlides = false;
	}

	function setTool(tool: string): void {
		if (!isPresenterPointerTool(tool)) {
			return;
		}
		const pointer = snapshot.pointer ?? { x: 0.5, y: 0.5, color: '#ef4444', tool: 'none' };
		onupdate({ pointer: { ...pointer, tool: pointer.tool === tool ? 'none' : tool } });
	}

	function zoomBy(direction: 1 | -1): void {
		onupdate({
			zoom: stepPresenterZoom(snapshot.zoom ?? clampPresenterZoom({}), direction),
		});
	}

	/** Dispatch a strip control id onto the console's behaviour. */
	function onControl(id: string): void {
		switch (id) {
			case 'timer-toggle':
				onupdate({ paused: !timer.paused });
				break;
			case 'timer-reset':
				onupdate({ paused: false, elapsedMs: 0 });
				break;
			case 'all-slides':
				showSlides = true;
				break;
			case 'zoom-in':
				zoomBy(1);
				break;
			case 'zoom-out':
				zoomBy(-1);
				break;
			case 'zoom-reset':
				onupdate({ zoom: clampPresenterZoom({}) });
				break;
			case 'blackout-black':
				onupdate({ blackout: snapshot.blackout === 'black' ? 'none' : 'black' });
				break;
			case 'blackout-white':
				onupdate({ blackout: snapshot.blackout === 'white' ? 'none' : 'white' });
				break;
			case 'captions':
				oncaptions();
				break;
			case 'audience':
				onaudience();
				break;
			case 'swap-displays':
				onswap();
				break;
			case 'end':
				onexit();
				break;
			default:
				setTool(id);
		}
	}
</script>

<div
	class="pptx-svelte-presenter"
	role="dialog"
	aria-label={t('pptx.presenter.presenterView')}
	style={metricVars}
>
	<PresenterConsoleStrip {snapshot} {audienceOpen} onselect={onControl} />

	<div class="pptx-svelte-presenter-body">
		<PresenterStage
			slide={slides[current]}
			{current}
			total={slides.length}
			{canvasSize}
			{mediaDataUrls}
			zoom={snapshot.zoom}
			advances={paneAdvances}
			onadvance={() => onmove(1)}
			{snapshot}
			{onupdate}
		/>

		<PresenterNotesRail
			{slides}
			{current}
			{canvasSize}
			{mediaDataUrls}
			{now}
			{elapsed}
			{notesSize}
			{activeCustomShow}
			{authoredRange}
			{onmove}
			onnotessize={setNotesSize}
		/>
	</div>

	<!-- Elapsed-time pacing bar: one fill is `PRESENTER_TIMER_SEGMENT_MS`, the
	     five-minute interval PowerPoint's own console paces a talk in. -->
	<div
		class="pptx-svelte-presenter-progress"
		role="progressbar"
		aria-valuemin={0}
		aria-valuemax={100}
		aria-valuenow={Math.round(progress.percent)}
		aria-label={t(PRESENTER_RAIL_LABEL_KEYS.timerProgress)}
		title={t('pptx.presenter.timerTitle', {
			elapsed: formatElapsed(elapsed),
			segment: progress.segment + 1,
		})}
	>
		<div style={`width:${progress.percent}%`}></div>
	</div>

	{#if showSlides}
		<PresenterSlideNavigator
			{slides}
			{current}
			{canvasSize}
			{mediaDataUrls}
			onselect={(index) => {
				onnavigate(index);
				closeNavigator();
			}}
			onclose={closeNavigator}
		/>
	{/if}
</div>

<style>
	.pptx-svelte-presenter {
		position: absolute;
		z-index: var(--pptx-pv-z);
		inset: 0;
		display: flex;
		flex-direction: column;
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
	}

	.pptx-svelte-presenter-body {
		display: flex;
		min-height: 0;
		flex: 1;
	}

	.pptx-svelte-presenter-progress {
		flex-shrink: 0;
		width: 100%;
		height: var(--pptx-pv-progress-h);
		background: var(--pptx-muted, var(--office-surface, #f3f4f6));
	}

	.pptx-svelte-presenter-progress > div {
		height: 100%;
		background: var(--pptx-primary, var(--office-accent, #2563eb));
		transition: width 1s linear;
	}
</style>
