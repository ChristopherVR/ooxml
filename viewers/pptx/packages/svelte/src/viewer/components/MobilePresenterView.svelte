<script lang="ts">
	/**
	 * MobilePresenterView: the single-column phone layout of presenter view.
	 *
	 * Shown instead of the split-screen `PresenterView` on a phone (the overlays
	 * branch on `useMobileViewport`, the rule React, Vue and Angular switch on).
	 * Svelte used to show the desktop console there, whose rail keeps a 260px
	 * minimum, so on a 412px phone the current slide was about 150px wide.
	 *
	 * Top to bottom: header (elapsed timer, counter, exit), the desktop strip's
	 * ink tools, the current slide fitted to the screen, the next-slide thumbnail,
	 * scrollable speaker notes and Prev / Next; offset by the safe-area insets.
	 * In landscape the slide sits on the left and the rest on the right. The
	 * layout, fit, labels and tool rules are the shared `presenter-mobile`
	 * helpers, so this file only maps them onto the template.
	 *
	 * The armed tool draws on the slide into the session snapshot through the
	 * shared `createPresenterInkPointerHandlers`, and the snapshot's ink and laser
	 * are mirrored on this slide, so the audience display shows what the
	 * presenter draws on the phone.
	 */
	import type { PptxSlide } from 'pptx-viewer-core';
	import {
		createPresenterInkPointerHandlers,
		formatMobileElapsed,
		mobilePresenterInkRequest,
		mobilePresenterInkViewState,
		mobilePresenterLayout,
		mobileSlideCounter,
		nextPresentedSlide,
		PRESENTER_RAIL_LABEL_KEYS,
		presenterElapsed,
		presenterNextDisabled,
		presenterPrevDisabled,
	} from 'ooxml-ui/pptx';
	import type {
		AuthoredSlideRange,
		CanvasSize,
		PresentationSnapshot,
		PresenterConsoleRequestEvent,
		PresenterConsoleViewState,
		PresenterTimerState,
		ShowOrderCustomShow,
		ViewportClientSize,
	} from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import { styleToString } from '../style';
	import { viewportClientSize } from '../viewport-client-size';
	import MobilePresenterDetails from './MobilePresenterDetails.svelte';
	import PresentationInkMirror from './PresentationInkMirror.svelte';
	import SlideStage from './SlideStage.svelte';

	const {
		slides,
		current,
		canvasSize,
		mediaDataUrls,
		timer,
		activeCustomShow,
		authoredRange,
		onmove,
		onexit,
		snapshot,
		onupdate,
	}: {
		slides: PptxSlide[];
		current: number;
		canvasSize: CanvasSize;
		mediaDataUrls: Map<string, string>;
		/** The presenter session timer behind the elapsed time. */
		timer: PresenterTimerState;
		/** The custom show playback is restricted to; drives the next-slide preview. */
		activeCustomShow?: ShowOrderCustomShow | null;
		/** `p:showPr/p:sldRg`; drives the next-slide preview alongside `activeCustomShow`. */
		authoredRange?: AuthoredSlideRange | null;
		/** Step the SHOW, so hidden slides are skipped (the host owns show order). */
		onmove: (direction: -1 | 1) => void;
		onexit: () => void;
		/** The presenter session snapshot (armed tool, ink and laser). */
		snapshot: PresentationSnapshot;
		onupdate: (patch: Partial<PresentationSnapshot>) => void;
	} = $props();

	const t = useTranslator();

	let now = $state(Date.now());
	$effect(() => {
		const tick = setInterval(() => (now = Date.now()), 1000);
		return () => clearInterval(tick);
	});
	const elapsedText = $derived(formatMobileElapsed(presenterElapsed(timer, now)));

	const slide = $derived(slides[current]);
	// The slide the next advance really lands on (hidden slides, custom show, range).
	const nextSlide = $derived(nextPresentedSlide(slides, current, activeCustomShow, authoredRange));
	const counterText = $derived(mobileSlideCounter(current, slides.length));
	// The desktop console's rules: Next stays live on the last slide so the
	// presenter reaches the end-of-show screen and finishes.
	const prevDisabled = $derived(presenterPrevDisabled(current));
	const nextDisabled = presenterNextDisabled();

	// The slide fits the measured pane with the deck's aspect (the width in
	// portrait, the width and height in landscape, beside the notes).
	let host = $state<ViewportClientSize>({ width: 0, height: 0 });
	let pane = $state<ViewportClientSize>({ width: 0, height: 0 });
	const layout = $derived(mobilePresenterLayout(canvasSize, host, pane));
	// touch-action: a stroke must not scroll the page or pull it to refresh.
	const slideBoxStyle = $derived(
		`width:${layout.slide.width}px;height:${layout.slide.height}px;touch-action:none`,
	);

	const inkTools = $derived<PresenterConsoleViewState>({
		...mobilePresenterInkViewState(snapshot),
		translate: t,
	});
	function onInkTool(event: PresenterConsoleRequestEvent): void {
		const patch = mobilePresenterInkRequest(event.detail.id, snapshot);
		if (patch) {
			onupdate(patch);
		}
	}
	const ink = createPresenterInkPointerHandlers({
		getSnapshot: () => snapshot,
		update: (patch) => onupdate(patch),
	});
</script>

{#if !slide}
	<div class="pptx-svelte-mpresenter pptx-svelte-mpresenter-empty">
		{t(PRESENTER_RAIL_LABEL_KEYS.noSlides)}
	</div>
{:else}
	<div
		class="pptx-svelte-mpresenter"
		role="region"
		aria-label={t('pptx.presenter.presenterView')}
		data-pptx-mpresenter-orientation={layout.orientation}
		style={styleToString(layout.root)}
		use:viewportClientSize={(size) => (host = size)}
	>
		<div class="pptx-svelte-mpresenter-header" style={styleToString(layout.header)}>
			<div class="pptx-svelte-mpresenter-timer">
				<small>{t('pptx.presenter.elapsed')}</small>
				<span class="pptx-svelte-mpresenter-elapsed">{elapsedText}</span>
			</div>
			<span class="pptx-svelte-mpresenter-counter">{counterText}</span>
			<button
				type="button"
				class="pptx-svelte-mpresenter-exit"
				title={t('pptx.presenter.endPresentation')}
				aria-label={t('pptx.presenter.endPresentation')}
				onclick={onexit}
			>
				<span aria-hidden="true">&#x2715;</span>
			</button>
		</div>

		<pptx-ui-presenter-console
			class="pptx-svelte-mpresenter-tools"
			style={styleToString(layout.tools)}
			state={inkTools}
			onpresenter-console-request={onInkTool}
		></pptx-ui-presenter-console>

		<div
			class="pptx-svelte-mpresenter-main"
			data-pptx-mpresenter-main
			style={styleToString(layout.main)}
			use:viewportClientSize={(size) => (pane = size)}
		>
			<div
				class="pptx-svelte-mpresenter-stage"
				data-pptx-presenter-slide
				role="presentation"
				style={slideBoxStyle}
				onpointerdown={ink.onPointerDown}
				onpointermove={ink.onPointerMove}
				onpointerup={ink.onPointerUp}
				onpointercancel={ink.onPointerCancel}
			>
				<SlideStage {slide} {canvasSize} {mediaDataUrls} scale={layout.slide.scale} />
				<PresentationInkMirror {snapshot} />
			</div>
		</div>

		<MobilePresenterDetails
			{slide}
			{nextSlide}
			{canvasSize}
			{mediaDataUrls}
			{layout}
			{prevDisabled}
			{nextDisabled}
			{onmove}
		/>
	</div>
{/if}

<style>
	.pptx-svelte-mpresenter {
		position: absolute;
		z-index: 50;
		inset: 0;
		display: flex;
		flex-direction: column;
		padding: env(safe-area-inset-top, 0px) env(safe-area-inset-right, 0px)
			env(safe-area-inset-bottom, 0px) env(safe-area-inset-left, 0px);
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
	}

	.pptx-svelte-mpresenter-empty {
		align-items: center;
		justify-content: center;
	}

	small {
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 10px;
		letter-spacing: 0.08em;
		text-transform: uppercase;
		white-space: nowrap;
	}

	.pptx-svelte-mpresenter-header {
		display: flex;
		flex-shrink: 0;
		align-items: center;
		justify-content: space-between;
		gap: 12px;
		padding: 8px 16px;
		border-bottom: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
	}

	.pptx-svelte-mpresenter-timer {
		display: flex;
		flex-direction: column;
	}

	.pptx-svelte-mpresenter-elapsed,
	.pptx-svelte-mpresenter-counter {
		font-family: ui-monospace, monospace;
		font-variant-numeric: tabular-nums;
	}

	.pptx-svelte-mpresenter-elapsed {
		color: var(--pptx-primary, var(--office-accent, #2563eb));
		font-size: 18px;
	}

	.pptx-svelte-mpresenter-counter {
		font-size: 14px;
	}

	button {
		display: inline-flex;
		align-items: center;
		justify-content: center;
		gap: 6px;
		min-width: 44px;
		min-height: 44px;
		border: 0;
		border-radius: 4px;
		background: var(--pptx-secondary, var(--office-surface, #e5e7eb));
		color: inherit;
		font: inherit;
		cursor: pointer;
	}

	button:disabled {
		opacity: 0.4;
		cursor: not-allowed;
	}

	.pptx-svelte-mpresenter-exit {
		background: transparent;
	}

	.pptx-svelte-mpresenter-tools {
		flex-shrink: 0;
	}

	.pptx-svelte-mpresenter-main {
		display: flex;
		flex-shrink: 0;
		align-items: center;
		justify-content: center;
		background: #000;
	}

	.pptx-svelte-mpresenter-stage {
		position: relative;
		flex-shrink: 0;
		overflow: hidden;
	}
</style>
