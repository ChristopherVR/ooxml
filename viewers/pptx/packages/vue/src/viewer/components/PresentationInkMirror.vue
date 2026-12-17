<script setup lang="ts">
/**
 * PresentationInkMirror: the presenter's ink and laser, mirrored from the
 * session snapshot. Mount it INSIDE the box the slide is drawn in: the snapshot
 * carries fractions of the slide, so a layer over a letterboxed display would
 * put them beside the content they mark. Geometry, widths and stacking are the
 * shared `presenterInkMirror` every binding maps.
 */
import {
	PRESENTER_MIRROR_LAYER_STYLE,
	PRESENTER_MIRROR_PATH,
	PRESENTER_MIRROR_SVG,
	presenterInkMirror,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { computed } from 'vue';

const props = defineProps<{ snapshot: PresentationSnapshot }>();

const mirror = computed(() => presenterInkMirror(props.snapshot));
</script>

<template>
	<div
		v-if="mirror.paths.length > 0 || mirror.laser"
		data-pptx-ink-mirror
		:style="PRESENTER_MIRROR_LAYER_STYLE"
	>
		<svg
			v-if="mirror.paths.length > 0"
			:style="PRESENTER_MIRROR_LAYER_STYLE"
			:viewBox="PRESENTER_MIRROR_SVG.viewBox"
			:preserveAspectRatio="PRESENTER_MIRROR_SVG.preserveAspectRatio"
			aria-hidden="true"
		>
			<path
				v-for="path in mirror.paths"
				:key="path.id"
				:d="path.d"
				:fill="PRESENTER_MIRROR_PATH.fill"
				:stroke="path.stroke"
				:stroke-width="path.strokeWidth"
				:vector-effect="PRESENTER_MIRROR_PATH.vectorEffect"
				:stroke-linecap="PRESENTER_MIRROR_PATH.strokeLinecap"
				:stroke-linejoin="PRESENTER_MIRROR_PATH.strokeLinejoin"
				:opacity="path.opacity"
			/>
		</svg>
		<div v-if="mirror.laser" data-pptx-laser :style="mirror.laser" />
	</div>
</template>
