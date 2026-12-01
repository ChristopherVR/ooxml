<script setup lang="ts">
/** A host's file card: slide `slideIndex` of `content`, drawn without opening the deck. */
import { loadSlideThumbnail, SlideThumbnail } from 'pptx-vue-viewer';
import type { LoadedSlideThumbnail } from 'pptx-vue-viewer';
import { shallowRef, watchEffect } from 'vue';

import {
	HOST_FILE_THUMBNAIL_LABEL,
	HOST_FILE_THUMBNAIL_STYLE,
	hostFileThumbnailOptions,
} from '../../shared/host-file-thumbnail';
import { cssText } from '../../shared/host-thumbnail-strip';

const props = defineProps<{ content: Uint8Array; slideIndex: number }>();
const thumbnail = shallowRef<LoadedSlideThumbnail | null>(null);

watchEffect((onCleanup) => {
	let current = true;
	const loading = loadSlideThumbnail(props.content, hostFileThumbnailOptions(props.slideIndex));
	loading.then((loaded) => current && (thumbnail.value = loaded)).catch(() => {});
	onCleanup(() => {
		current = false;
		thumbnail.value = null;
		loading.then((loaded) => loaded.dispose()).catch(() => {});
	});
});
</script>

<template>
	<figure
		:aria-label="HOST_FILE_THUMBNAIL_LABEL"
		:data-slide-count="thumbnail?.slideCount"
		:style="cssText(HOST_FILE_THUMBNAIL_STYLE)"
	>
		<SlideThumbnail
			v-if="thumbnail"
			:slide="thumbnail.slide"
			:template-elements="thumbnail.templateElements"
			:canvas-size="thumbnail.canvasSize"
			:media-data-urls="thumbnail.mediaDataUrls"
			:header-footer="thumbnail.headerFooter"
			:custom-properties="thumbnail.customProperties"
			:first-slide-number="thumbnail.firstSlideNumber"
			:theme="thumbnail.theme"
			:table-style-map="thumbnail.tableStyleMap"
		/>
	</figure>
</template>
