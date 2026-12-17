<script setup lang="ts">
import {
	PRESENTER_CONSOLE_CLASSES,
	PRESENTER_RAIL_LABEL_KEYS,
	presenterConsoleSlideFit,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresentationZoomState } from 'ooxml-ui/pptx';
/**
 * PresenterStagePane - the left 70% of the presenter console: the current
 * slide, scaled to fit and zoomable, plus PowerPoint's "Slide n of m" badge.
 *
 * Split out of `PresenterView.vue` to keep that file inside the repo's
 * 300-line ceiling once the control strip moved into it. Clicking the pane
 * advances the show (the way presenters actually drive a deck) unless a drawing
 * tool owns the pointer, in which case the pane draws (pen, highlighter, eraser,
 * laser) into the session snapshot through the shared `createPresenterInkInput`,
 * and the audience display mirrors it.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import { computed, ref } from 'vue';
import { useI18n } from 'vue-i18n';

import { useElementClientSize } from '../composables/useElementClientSize';
import { usePresenterInk } from '../composables/usePresenterInk';
import type { CanvasSize } from '../types';
import PresentationInkMirror from './PresentationInkMirror.vue';
import SlideStage from './SlideStage.vue';

const props = defineProps<{
	slide: PptxSlide;
	canvasSize: CanvasSize;
	mediaDataUrls: Map<string, string>;
	slideNumber: number;
	slideCount: number;
	zoom?: PresentationZoomState;
	advancesOnClick: boolean;
	snapshot: PresentationSnapshot;
}>();

const emit = defineEmits<{
	(e: 'advance'): void;
	(e: 'update-snapshot', patch: Partial<PresentationSnapshot>): void;
}>();

const { t } = useI18n();
const classes = PRESENTER_CONSOLE_CLASSES;

function onClick(): void {
	if (props.advancesOnClick) {
		emit('advance');
	}
}

// Ink capture, measured against the slide box itself (the element the handlers
// are on), so a letterboxed pane never skews a point.
const ink = usePresenterInk(
	() => props.snapshot,
	(patch) => emit('update-snapshot', patch),
);

// The slide fits the measured pane (shared `presenterConsoleSlideFit`), as
// React's console does. It was drawn in a fixed 760 x 460 box, so a narrow pane
// (from 768px wide, below which the phone console takes over) cut it off.
const paneEl = ref<HTMLElement | null>(null);
const paneSize = useElementClientSize(paneEl);
const fit = computed(() => presenterConsoleSlideFit(props.canvasSize, paneSize.value));
const mainScale = computed(() => fit.value.scale);
const frameStyle = computed(() => ({
	width: `${fit.value.width}px`,
	height: `${fit.value.height}px`,
	transform: `scale(${props.zoom?.scale ?? 1})`,
	transformOrigin: `${(props.zoom?.originX ?? 0.5) * 100}% ${(props.zoom?.originY ?? 0.5) * 100}%`,
	// A pen stroke on a touch screen must not scroll or zoom the console.
	touchAction: 'none',
}));
</script>

<template>
	<div
		ref="paneEl"
		role="presentation"
		data-pptx-presenter-slide
		class="pptx-vue-presenter-main"
		:class="[classes.main, { 'cursor-pointer': advancesOnClick }]"
		@click="onClick"
	>
		<div
			class="pptx-vue-presenter-stage relative flex-shrink-0 overflow-hidden"
			:style="frameStyle"
			@pointerdown="ink.onPointerDown"
			@pointermove="ink.onPointerMove"
			@pointerup="ink.onPointerUp()"
			@pointercancel="ink.onPointerUp()"
		>
			<SlideStage
				:slide="slide"
				:canvas-size="canvasSize"
				:media-data-urls="mediaDataUrls"
				:scale="mainScale"
			/>
			<PresentationInkMirror :snapshot="snapshot" />
		</div>
		<div
			class="pptx-vue-presenter-slide-label mt-3 select-none font-mono text-xs tabular-nums text-white/50"
		>
			{{ t(PRESENTER_RAIL_LABEL_KEYS.slideLabel, { current: slideNumber, total: slideCount }) }}
		</div>
	</div>
</template>
