<script lang="ts">
	/**
	 * AccessibilityPane: the frame around the accessibility findings. The viewer shows it over the
	 * slide, whichever ribbon tab is open; a Review tab without a viewer around it shows it itself.
	 */
	import type { PptxSlide } from 'pptx-viewer-core';

	import { useTranslator } from '../../../../i18n/context';
	import ReviewAccessibilityPanel from './ReviewAccessibilityPanel.svelte';

	const {
		slides,
		onnavigate,
		onclose,
		floating = false,
	}: {
		slides: readonly PptxSlide[];
		onnavigate: (slideIndex: number, elementId?: string) => void;
		onclose: () => void;
		/** Over the slide area of the viewer instead of under the ribbon group. */
		floating?: boolean;
	} = $props();
	const t = useTranslator();
</script>

<!-- Named after the panel, never after the tab: the cross-binding ribbon
     inventory treats a `role="dialog"` carrying the ACTIVE TAB's name as a
     backstage overlay and reads the tab's controls out of it instead of
     out of the ribbon row. -->
<div
	class="pptx-svelte-review-panel"
	class:floating
	role="dialog"
	aria-label={t('pptx.accessibility.title')}
>
	<button
		type="button"
		class="pptx-svelte-review-close"
		aria-label={t('pptx.common.close')}
		onclick={onclose}
	>
		x
	</button>
	<ReviewAccessibilityPanel {slides} {onnavigate} />
</div>

<style>
	.pptx-svelte-review-panel {
		position: absolute;
		z-index: 40;
		top: calc(100% + 8px);
		left: 0;
		display: flex;
		gap: 12px;
		width: min(920px, calc(100vw - 32px));
		max-height: min(520px, calc(100vh - 180px));
		padding: 12px;
		overflow: auto;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		box-shadow: 0 12px 32px rgb(0 0 0 / 35%);
	}
	.pptx-svelte-review-panel.floating {
		inset: auto 16px 40px auto;
		width: min(420px, calc(100% - 32px));
	}
	.pptx-svelte-review-close {
		position: absolute;
		top: 6px;
		right: 8px;
		border: 0;
		background: transparent;
		color: inherit;
		cursor: pointer;
		font: inherit;
	}
</style>
