<script lang="ts">
	/** A host's file card: slide `slideIndex` of `content`, drawn without opening the deck. */
	import { loadSlideThumbnail, SlideThumbnail } from 'pptx-svelte-viewer';
	import type { LoadedSlideThumbnail } from 'pptx-svelte-viewer';

	import {
		HOST_FILE_THUMBNAIL_LABEL,
		HOST_FILE_THUMBNAIL_STYLE,
		hostFileThumbnailOptions,
	} from '../../shared/host-file-thumbnail';
	import { cssText } from '../../shared/host-thumbnail-strip';

	const { content, slideIndex }: { content: ArrayBuffer | Uint8Array; slideIndex: number } =
		$props();
	let thumbnail = $state.raw<LoadedSlideThumbnail>();

	$effect(() => {
		let current = true;
		const loading = loadSlideThumbnail(content, hostFileThumbnailOptions(slideIndex));
		loading.then((loaded) => current && (thumbnail = loaded)).catch(() => {});
		return () => {
			current = false;
			thumbnail = undefined;
			loading.then((loaded) => loaded.dispose()).catch(() => {});
		};
	});
</script>

<figure
	aria-label={HOST_FILE_THUMBNAIL_LABEL}
	data-slide-count={thumbnail?.slideCount}
	style={cssText(HOST_FILE_THUMBNAIL_STYLE)}
>
	{#if thumbnail}
		<SlideThumbnail
			slide={thumbnail.slide}
			templateElements={thumbnail.templateElements}
			canvasSize={thumbnail.canvasSize}
			mediaDataUrls={thumbnail.mediaDataUrls}
			fieldContext={thumbnail.fieldContext}
			tableStyleContext={thumbnail.tableStyleContext}
		/>
	{/if}
</figure>
