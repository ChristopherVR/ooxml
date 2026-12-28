<script lang="ts">
	/**
	 * The "End of slide show" black screen shown past the last slide when
	 * Options > Advanced > "End with black slide" is on. Any click (or
	 * Enter/Space via the button semantics) exits the presentation.
	 *
	 * Without `onexit` (an audience display, which cannot leave the show) the
	 * screen is inert and its caption, `labelKey`, does not offer to exit (#1138).
	 */
	import { useTranslator } from '../../i18n/context';

	const {
		onexit,
		labelKey = 'pptx.presentation.endOfSlideShow',
	}: { onexit?: (() => void) | undefined; labelKey?: string } = $props();
	const t = useTranslator();
</script>

<button
	type="button"
	class="pptx-svelte-presentation-end"
	data-pptx-end-of-show
	disabled={!onexit}
	onclick={() => onexit?.()}
>
	{t(labelKey)}
</button>

<style>
	.pptx-svelte-presentation-end {
		position: absolute;
		inset: 0;
		z-index: 80;
		display: grid;
		place-items: center;
		border: 0;
		background: #000;
		color: #9ca3af;
		font:
			14px system-ui,
			sans-serif;
		cursor: pointer;
	}

	.pptx-svelte-presentation-end:disabled {
		cursor: default;
	}
</style>
