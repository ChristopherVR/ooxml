<script lang="ts">
	/**
	 * The presenter's ink and laser, mirrored from the session snapshot. Mount it
	 * INSIDE the box the slide is drawn in: the snapshot carries fractions of the
	 * slide, so a layer over a letterboxed display would put them beside the
	 * content they mark. Geometry, widths and stacking are the shared
	 * `presenterInkMirror` every binding maps.
	 */
	import {
		PRESENTER_MIRROR_LAYER_STYLE,
		PRESENTER_MIRROR_PATH,
		PRESENTER_MIRROR_SVG,
		presenterInkMirror,
	} from 'ooxml-ui/pptx';
	import type { PresentationSnapshot } from 'ooxml-ui/pptx';

	import { styleToString } from '../style/css';

	const { snapshot }: { snapshot: PresentationSnapshot } = $props();
	const mirror = $derived(presenterInkMirror(snapshot));
	const layerStyle = styleToString(PRESENTER_MIRROR_LAYER_STYLE);
</script>

{#if mirror.paths.length > 0 || mirror.laser}
	<div data-pptx-ink-mirror style={layerStyle}>
		{#if mirror.paths.length > 0}
			<svg
				style={layerStyle}
				viewBox={PRESENTER_MIRROR_SVG.viewBox}
				preserveAspectRatio={PRESENTER_MIRROR_SVG.preserveAspectRatio}
				aria-hidden="true"
			>
				{#each mirror.paths as path (path.id)}
					<path
						d={path.d}
						fill={PRESENTER_MIRROR_PATH.fill}
						stroke={path.stroke}
						stroke-width={path.strokeWidth}
						vector-effect={PRESENTER_MIRROR_PATH.vectorEffect}
						stroke-linecap={PRESENTER_MIRROR_PATH.strokeLinecap}
						stroke-linejoin={PRESENTER_MIRROR_PATH.strokeLinejoin}
						opacity={path.opacity}
					/>
				{/each}
			</svg>
		{/if}
		{#if mirror.laser}
			<div data-pptx-laser style={styleToString(mirror.laser)}></div>
		{/if}
	</div>
{/if}
