<script setup lang="ts">
import {
	activateCommentMarker,
	buildCommentMarkers,
	COMMENT_MARKER_SIZE,
	UNREAD_COMMENT_LABEL_KEY,
	UNREAD_LABEL_CLASS,
} from 'ooxml-ui/pptx';
import type { PptxComment } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { useCommentRead } from '../composables/useCommentReadState';
import type { CanvasSize } from '../types';

/**
 * CommentMarkersOverlay: numbered comment marker dots drawn over the slide
 * canvas. Vue port of the React `canvas/CommentMarkersOverlay.tsx`. The
 * descriptors (position clamped to the slide or a 4-column grid fallback,
 * 1-based numbering, and the `"<author>: <text>"` tooltip) come from the
 * shared `buildCommentMarkers`, so markers match every other binding.
 */
const props = defineProps<{
	comments: PptxComment[];
	canvasSize: CanvasSize;
}>();

const emit = defineEmits<{
	'marker-click': [commentId: string];
}>();

const { t } = useI18n();
const read = useCommentRead();

const half = COMMENT_MARKER_SIZE / 2;

const markers = computed(() =>
	buildCommentMarkers(
		props.comments,
		props.canvasSize.width,
		props.canvasSize.height,
		t('pptx.comments.unknownAuthor'),
		read.value.isNewThread,
	),
);
</script>

<template>
	<div class="pointer-events-none absolute inset-0 z-[45]">
		<button
			v-for="marker in markers"
			:key="marker.commentId"
			type="button"
			class="pptx-vue-comment-marker pointer-events-auto absolute flex cursor-pointer items-center justify-center rounded-full border-2 border-white text-[10px] font-bold leading-none text-white shadow"
			:style="{
				left: `${marker.x - half}px`,
				top: `${marker.y - half}px`,
				width: `${COMMENT_MARKER_SIZE}px`,
				height: `${COMMENT_MARKER_SIZE}px`,
				backgroundColor: 'rgba(255, 165, 0, 0.9)',
			}"
			:title="marker.title"
			:aria-label="marker.title"
			:data-pptx-comment-marker="marker.commentId"
			:data-pptx-comment-unread="marker.unread.marker"
			:aria-describedby="marker.unread.labelId"
			@click="activateCommentMarker($event, () => emit('marker-click', marker.commentId))"
		>
			{{ marker.label }}
			<span v-if="marker.unread.unread" :id="marker.unread.labelId" :class="UNREAD_LABEL_CLASS">{{
				t(UNREAD_COMMENT_LABEL_KEY)
			}}</span>
		</button>
	</div>
</template>
