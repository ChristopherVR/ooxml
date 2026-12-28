<script lang="ts">
	import { declarationsText, type Extrusion3DData, type Extrusion3dCss } from 'ooxml-ui/pptx';

	const { data }: { data: Extrusion3DData } = $props();

	function css(style: Extrusion3dCss): string {
		return declarationsText(
			Object.fromEntries(
				Object.entries(style).map(([key, value]) => [
					key,
					typeof value === 'number' && Number.isFinite(value) ? `${value}px` : value,
				]),
			),
		);
	}

	const materialStyle = $derived(
		data.materialOverlay
			? css({
					position: 'absolute',
					inset: 0,
					backgroundImage: data.materialOverlay,
					pointerEvents: 'none',
					borderRadius: 'inherit',
					transform: String(data.frontFaceStyle.transform ?? ''),
					transformStyle: 'preserve-3d',
					backfaceVisibility: 'hidden',
					mixBlendMode: 'normal',
				})
			: undefined,
	);
</script>

{#if data.hasExtrusion && data.panels.length > 0}
	<div class="pptx-svelte-extrusion" style={css(data.wrapperStyle)} aria-hidden="true">
		{#each data.panels as panel (panel.side)}
			<div
				class="pptx-svelte-extrusion-panel"
				data-side={panel.side}
				style={css(panel.style)}
			></div>
		{/each}
		{#if materialStyle}<div class="pptx-svelte-extrusion-material" style={materialStyle}></div>{/if}
	</div>
{/if}
