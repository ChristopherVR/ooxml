<script lang="ts">
	/**
	 * The lower regions of the phone presenter console: the next-slide thumbnail,
	 * the speaker notes and Prev / Next. Split out of `MobilePresenterView.svelte`
	 * to keep that file inside the 300-line budget. It renders no wrapper, so each
	 * region stays a direct child of the console and takes its own grid area in
	 * landscape (shared `mobilePresenterLayout`).
	 */
	import type { PptxSlide } from 'pptx-viewer-core';
	import { mobileNextThumbSize, notesSegmentsToSpans } from 'ooxml-ui/pptx';
	import type { CanvasSize, MobilePresenterLayout } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import { styleToString } from '../style';
	import SlideStage from './SlideStage.svelte';

	const {
		slide,
		nextSlide,
		canvasSize,
		mediaDataUrls,
		layout,
		prevDisabled,
		nextDisabled,
		onmove,
	}: {
		slide: PptxSlide;
		/** The slide the next advance lands on, or undefined at the end of the show. */
		nextSlide: PptxSlide | undefined;
		canvasSize: CanvasSize;
		mediaDataUrls: Map<string, string>;
		layout: MobilePresenterLayout;
		prevDisabled: boolean;
		nextDisabled: boolean;
		onmove: (direction: -1 | 1) => void;
	} = $props();

	const t = useTranslator();
	const thumb = $derived(mobileNextThumbSize(canvasSize.width, canvasSize.height));
	const spans = $derived(notesSegmentsToSpans(slide.notesSegments ?? []));
	const plainNotes = $derived((slide.notes ?? '').trim());
</script>

<div class="pptx-svelte-mpresenter-next" style={styleToString(layout.next)}>
	<small>{t('pptx.presenter.nextSlidePreview')}</small>
	{#if nextSlide}
		<div
			class="pptx-svelte-mpresenter-thumb"
			style={`width:${thumb.width}px;height:${thumb.height}px`}
		>
			<SlideStage slide={nextSlide} {canvasSize} {mediaDataUrls} scale={thumb.scale} />
		</div>
	{:else}
		<em>{t('pptx.presenter.endOfPresentation')}</em>
	{/if}
</div>

<div class="pptx-svelte-mpresenter-notes" style={styleToString(layout.notes)}>
	<small>{t('pptx.presenter.speakerNotes')}</small>
	<div class="pptx-svelte-mpresenter-notes-body">
		{#if spans.length > 0}
			{#each spans as span (span.key)}
				{#if span.kind === 'break'}
					<br />
				{:else}
					<span style={styleToString(span.style)}
						>{#if span.mathMl}{@html span.mathMl}{:else}{span.text}{/if}</span
					>
				{/if}
			{/each}
		{:else if plainNotes}
			{plainNotes}
		{:else}
			<em>{t('pptx.presenter.noNotes')}</em>
		{/if}
	</div>
</div>

<div class="pptx-svelte-mpresenter-ctl" style={styleToString(layout.controls)}>
	<button
		type="button"
		data-pptx-presenter-control="prev"
		disabled={prevDisabled}
		title={t('pptx.presenter.previousSlide')}
		aria-label={t('pptx.presenter.previousSlide')}
		onclick={() => onmove(-1)}
	>
		<span aria-hidden="true">&#x2039;</span>
		{t('pptx.presenter.prev')}
	</button>
	<button
		type="button"
		data-pptx-presenter-control="next"
		disabled={nextDisabled}
		title={t('pptx.presenter.nextSlide')}
		aria-label={t('pptx.presenter.nextSlide')}
		onclick={() => onmove(1)}
	>
		{t('pptx.presenter.next')}
		<span aria-hidden="true">&#x203A;</span>
	</button>
</div>

<style>
	small {
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 10px;
		letter-spacing: 0.08em;
		text-transform: uppercase;
		white-space: nowrap;
	}

	.pptx-svelte-mpresenter-next,
	.pptx-svelte-mpresenter-ctl {
		display: flex;
		flex-shrink: 0;
		align-items: center;
		gap: 12px;
		padding: 8px 16px;
	}

	.pptx-svelte-mpresenter-next {
		border-bottom: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
	}

	.pptx-svelte-mpresenter-thumb {
		position: relative;
		flex-shrink: 0;
		overflow: hidden;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 4px;
	}

	.pptx-svelte-mpresenter-notes {
		display: flex;
		min-height: 0;
		flex: 1;
		flex-direction: column;
		gap: 4px;
		padding: 8px 16px;
	}

	.pptx-svelte-mpresenter-notes-body {
		flex: 1;
		overflow-y: auto;
		padding: 8px 12px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 4px;
		font-size: 15px;
		line-height: 1.6;
		white-space: pre-wrap;
	}

	.pptx-svelte-mpresenter-ctl {
		justify-content: space-between;
		border-top: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		-webkit-user-select: none;
		user-select: none;
	}

	button {
		display: inline-flex;
		flex: 1;
		align-items: center;
		justify-content: center;
		gap: 6px;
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
</style>
