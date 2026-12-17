<script lang="ts">
	/**
	 * The presenter console's large current-slide pane.
	 *
	 * Split out of `PresenterView.svelte` to keep that file inside the repo's
	 * 300-line budget; it owns no state, only the zoomed frame, the slide-number
	 * badge and the click-to-advance affordance.
	 *
	 * Clicking the pane advances the show, the way PowerPoint's presenter console
	 * does: that is how presenters actually drive a deck, with the Next button and
	 * the keyboard as fallbacks. An armed drawing tool owns the pointer instead
	 * (shared `presenterPaneAdvancesOnClick`), so a click then annotates rather
	 * than jumping the deck out from under the stroke: the frame draws with the
	 * armed pen, highlighter, eraser or laser into the session snapshot through
	 * the shared `createPresenterInkInput`, and the audience display mirrors it.
	 */
	import type { PptxSlide } from 'pptx-viewer-core';
	import {
		createPresenterInkInput,
		PRESENTER_RAIL_LABEL_KEYS,
		presenterConsoleSlideFit,
		presenterInkPoint,
	} from 'ooxml-ui/pptx';
	import type {
		CanvasSize,
		PresentationSnapshot,
		PresentationZoomState,
		ViewportClientSize,
	} from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import { viewportClientSize } from '../viewport-client-size';
	import PresentationInkMirror from './PresentationInkMirror.svelte';
	import SlideStage from './SlideStage.svelte';

	const {
		slide,
		current,
		total,
		canvasSize,
		mediaDataUrls,
		zoom,
		advances,
		onadvance,
		snapshot,
		onupdate,
	}: {
		slide: PptxSlide | undefined;
		/** Zero-based; rendered one-based in the badge. */
		current: number;
		total: number;
		canvasSize: CanvasSize;
		mediaDataUrls: Map<string, string>;
		zoom: PresentationZoomState | undefined;
		/** Whether a click on the pane should step the show. */
		advances: boolean;
		onadvance: () => void;
		/** The presenter session snapshot (armed tool, ink and laser). */
		snapshot: PresentationSnapshot;
		onupdate: (patch: Partial<PresentationSnapshot>) => void;
	} = $props();

	const t = useTranslator();
	// The slide fits the measured pane (shared `presenterConsoleSlideFit`). It was
	// drawn in a fixed 760 x 460 box, so a phone, which gets this console, cut it off.
	let pane = $state<ViewportClientSize>({ width: 0, height: 0 });
	const fit = $derived(presenterConsoleSlideFit(canvasSize, pane));
	const scale = $derived(fit.scale);
	const frameStyle = $derived(
		[
			`width:${fit.width}px`,
			`height:${fit.height}px`,
			`transform:scale(${zoom?.scale ?? 1})`,
			`transform-origin:${(zoom?.originX ?? 0.5) * 100}% ${(zoom?.originY ?? 0.5) * 100}%`,
			// A pen stroke on a touch screen must not scroll or zoom the console.
			'touch-action:none',
		].join(';'),
	);

	function onPaneClick(): void {
		if (advances) {
			onadvance();
		}
	}

	// Ink capture, measured against the slide frame itself (the element the
	// handlers are on), so a letterboxed pane never skews a point.
	const ink = createPresenterInkInput({
		getSnapshot: () => snapshot,
		update: (patch) => onupdate(patch),
	});
	function slidePoint(event: PointerEvent) {
		return presenterInkPoint(event, (event.currentTarget as HTMLElement).getBoundingClientRect());
	}
	function onInkDown(event: PointerEvent): void {
		if (ink.pointerDown(slidePoint(event))) {
			(event.currentTarget as HTMLElement).setPointerCapture?.(event.pointerId);
		}
	}
	function onInkMove(event: PointerEvent): void {
		ink.pointerMove(slidePoint(event), event.buttons);
	}
</script>

<!-- svelte-ignore a11y_click_events_have_key_events -- keyboard nav is owned by the host -->
<section
	class="pptx-svelte-presenter-main"
	class:advances
	role="presentation"
	data-pptx-presenter-slide
	onclick={onPaneClick}
	use:viewportClientSize={(size) => (pane = size)}
>
	{#if slide}
		<div
			class="pptx-svelte-presenter-frame"
			style={frameStyle}
			role="presentation"
			onpointerdown={onInkDown}
			onpointermove={onInkMove}
			onpointerup={() => ink.pointerUp()}
			onpointercancel={() => ink.pointerUp()}
		>
			<SlideStage {slide} {canvasSize} {mediaDataUrls} {scale} />
			<PresentationInkMirror {snapshot} />
		</div>
		<span class="pptx-svelte-presenter-badge">
			{t('pptx.presenter.slideLabel', { current: current + 1, total })}
		</span>
	{:else}
		<span class="pptx-svelte-presenter-badge">{t(PRESENTER_RAIL_LABEL_KEYS.noSlides)}</span>
	{/if}
</section>

<style>
	.pptx-svelte-presenter-main {
		display: flex;
		min-width: 0;
		flex: var(--pptx-pv-main-flex);
		flex-direction: column;
		align-items: center;
		justify-content: center;
		gap: 12px;
		padding: var(--pptx-pv-main-pad);
		background: #000;
		overflow: hidden;
	}

	.pptx-svelte-presenter-main.advances {
		cursor: pointer;
	}

	.pptx-svelte-presenter-frame {
		position: relative;
		flex: 0 0 auto;
		overflow: hidden;
	}

	.pptx-svelte-presenter-badge {
		color: rgb(255 255 255 / 50%);
		font-family: ui-monospace, monospace;
		font-size: 12px;
		-webkit-user-select: none;
		user-select: none;
	}
</style>
