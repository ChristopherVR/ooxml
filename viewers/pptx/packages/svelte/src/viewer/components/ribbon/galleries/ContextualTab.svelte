<script lang="ts">
	/**
	 * ContextualTab: the body of a selection-driven tab (Shape Format, Picture
	 * Format, Table Design, Chart Design, SmartArt Design). Which groups it
	 * shows, and which galleries sit in them in which mode, is shared's
	 * `CONTEXTUAL_TAB_GROUPS`; this file only maps that list onto ribbon groups.
	 * A command group (Picture Format > Size) draws its shared strip as well.
	 */
	import { CONTEXTUAL_TAB_GROUPS } from 'ooxml-ui/pptx';
	import type { PictureRibbonState, RibbonContextualTabId, ToolbarActionId } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../../../i18n/context';
	import type { EditorState } from '../../../editor/editor-state.svelte';
	import type { ChromeUiState } from '../../../state/chrome-ui.svelte';
	import { useViewerOptions } from '../../../state/viewer-options-context';
	import ArrangeExtras from '../home/ArrangeExtras.svelte';
	import ArrangeHomeStrip from '../home/ArrangeHomeStrip.svelte';
	import ChartSelectionStrip from './ChartSelectionStrip.svelte';
	import { translatedOr } from './gallery-labels';
	import PictureSizeStrip from './PictureSizeStrip.svelte';
	import RibbonGallery from './RibbonGallery.svelte';

	const {
		tab,
		editor,
		hiddenActions,
		chromeUi,
		onselectionpane,
	}: {
		tab: RibbonContextualTabId;
		editor: EditorState;
		hiddenActions?: readonly ToolbarActionId[];
		chromeUi?: ChromeUiState | undefined;
		onselectionpane?: (() => void) | undefined;
	} = $props();
	const t = useTranslator();
	const optionsState = useViewerOptions();
	const groups = $derived(CONTEXTUAL_TAB_GROUPS[tab]);
	const picture = $derived<PictureRibbonState>({
		element: editor.selectedElement,
		selectedIds: editor.selectedElements.map((element) => element.id),
		slideIndex: editor.currentSlideIndex,
		followDataPoint: optionsState.options.advanced.chartPropertiesFollowDataPoint,
		editable: editor.editable,
		translate: t,
		slides: editor.slides,
		patch: (id, patch) => editor.applyElementPatch(id, patch),
		loadImage: (path) => editor.getHandler()?.getImageData(path) ?? Promise.resolve(undefined),
		loadPart: (path) =>
			editor.getHandler()?.getMediaArrayBuffer(path) ?? Promise.resolve(undefined),
		updateSlides: (update) => editor.commitSlides(update(editor.slides)),
		altText:
			chromeUi && ((section) => chromeUi.formatPane.requestFormatPane(section, { focus: true })),
		selectionPane: onselectionpane,
	});
</script>

<div class="pptx-svelte-ctxtab" data-ribbon-contextual-panel={tab}>
	{#each groups as group (group.group)}
		<pptx-ui-ribbon-group
			label={translatedOr(t, group.labelKey, group.label)}
			data-ribbon-group={group.group}
		>
			{#each group.galleries as placement (placement.control)}
				<RibbonGallery {placement} />
			{/each}
			{#if group.strip === 'picture-size'}
				<PictureSizeStrip {editor} {hiddenActions} />
			{:else if group.strip === 'chart-selection'}
				<ChartSelectionStrip {editor} />
			{/if}
			{#if group.pictureStrip === 'picture-arrange' || group.arrange}
				<ArrangeHomeStrip {editor} strip="align" />
				<ArrangeHomeStrip {editor} strip="flip" />
				<ArrangeExtras {editor} {hiddenActions} />
				<ArrangeHomeStrip {editor} strip="order" />
			{/if}
			{#if group.contextualStrip}
				<pptx-ui-contextual-ribbon group={group.group} state={picture}></pptx-ui-contextual-ribbon>
			{/if}
			{#if group.pictureStrip}
				<pptx-ui-picture-ribbon
					family={group.pictureStrip}
					state={picture}
				></pptx-ui-picture-ribbon>
			{/if}
		</pptx-ui-ribbon-group>
	{/each}
</div>

<style>
	.pptx-svelte-ctxtab {
		display: flex;
		align-items: stretch;
		flex-wrap: nowrap;
	}
</style>
