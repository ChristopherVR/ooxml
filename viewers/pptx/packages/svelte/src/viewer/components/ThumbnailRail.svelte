<script lang="ts">
	/**
	 * ThumbnailRail: vertical slide-thumbnail sidebar. Each thumbnail renders
	 * the real `SlideStage` at miniature scale, so thumbnails always match the
	 * main canvas.
	 */
	import ChevronDown from '@lucide/svelte/icons/chevron-down';
	import EyeOff from '@lucide/svelte/icons/eye-off';
	import {
		createDeferredRows,
		createRailFollow,
		createVirtualWindow,
		focusCurrentRow,
		isSlideRailInsertKey,
		cssPaint,
		railHasFocus,
		groupSlidesBySection,
		HIDDEN_SLIDE_DIM_OPACITY,
		HIDDEN_SLIDE_LABEL_KEY,
		HIDDEN_SLIDE_SLASH_GRADIENT,
		hiddenSlideCue,
		describedBy,
		UNREAD_LABEL_CLASS,
		UNREAD_SLIDE_LABEL_KEY,
		unreadSlideCue,
		sectionAddAfterSlideIndex,
		SLIDE_VIRTUALIZATION_THRESHOLD,
		EDITOR_SLIDE_RAIL_WIDTH,
		EDITOR_THUMBNAIL_WIDTH,
		editorThumbnailHeight,
		editorThumbnailStep,
	} from 'ooxml-ui/pptx';
	import type { SectionContextMenuCommandId } from 'ooxml-ui/pptx';
	import { tick } from 'svelte';

	import { useTranslator } from '../../i18n/context';
	import { useCommentRead } from '../state/comment-read-state.svelte';
	import type { ThumbnailRailProps } from './props';
	import SectionContextMenu from './SectionContextMenu.svelte';
	import SlideStage from './SlideStage.svelte';
	import { ThumbnailRailMenu } from './thumbnail-rail-menu.svelte';
	import ThumbnailContextMenu from './ThumbnailContextMenu.svelte';

	import './thumbnail-rail.css';

	const {
		slides,
		canvasSize,
		mediaDataUrls,
		current,
		deckLoad,
		onselect,
		editable = false,
		fullWidth = false,
		onmove,
		onaddslide,
		sections = [],
		onsectiontoggle,
		onsectionrename,
		onsectiondelete,
		onsectionmove,
		onaddslideafter,
		onduplicateslides,
		ondeleteslides,
		ontogglehideslides,
		onopenlayoutforslide,
		onaddsectionat,
	}: ThumbnailRailProps = $props();
	const read = useCommentRead();

	const t = useTranslator();
	const railMenu = new ThumbnailRailMenu(() => editable);
	const orderedIds = $derived(slides.map((s) => s.id));

	function onThumbClick(event: MouseEvent, index: number): void {
		const slide = slides[index];
		if (slide) {
			railMenu.onClick(event, slide.id, orderedIds);
		}
		onselect(index);
	}

	function onThumbContextMenu(event: MouseEvent, index: number): void {
		if (railMenu.openContextMenu(event.clientX, event.clientY, index, orderedIds)) {
			event.preventDefault();
		}
	}

	/** PowerPoint's Enter on a focused thumbnail inserts a new slide after it. */
	function onRailKeydown(event: KeyboardEvent): void {
		if (isSlideRailInsertKey(event) && editable) {
			event.preventDefault();
			onaddslideafter?.(current);
		}
	}

	const THUMB_WIDTH = EDITOR_THUMBNAIL_WIDTH;
	const thumbScale = $derived(canvasSize.width > 0 ? THUMB_WIDTH / canvasSize.width : 0.1);
	const thumbHeight = $derived(editorThumbnailHeight(canvasSize.width, canvasSize.height));
	const itemHeight = $derived(editorThumbnailStep(canvasSize.width, canvasSize.height));
	const sectionGroups = $derived(groupSlidesBySection(sections, slides));
	const hasSections = $derived(sections.length > 0);
	const shouldVirtualize = $derived(
		!hasSections && slides.length >= SLIDE_VIRTUALIZATION_THRESHOLD,
	);
	let draggedIndex = $state<number | null>(null);
	// eslint-disable-next-line prefer-const
	let railEl = $state<HTMLElement>();
	// The shared window reads scroll once per frame and reports only a change of
	// rendered rows, so the rail re-renders when a row enters, not per scroll event.
	const virtualWindow = createVirtualWindow({ totalItems: 0, itemHeight: 1 }, (range) => {
		virtualRange = range;
	});
	let virtualRange = $state.raw(virtualWindow.range);
	const renderedSlides = $derived.by(() => {
		const start = shouldVirtualize ? virtualRange.startIndex : 0;
		const end = shouldVirtualize ? virtualRange.endIndex : slides.length - 1;
		return slides.slice(start, end + 1).map((slide, offset) => ({ slide, index: start + offset }));
	});

	$effect(() => {
		virtualWindow.setShape({ totalItems: slides.length, itemHeight });
	});
	$effect(() => {
		virtualWindow.attach(railEl ?? null);
		return () => virtualWindow.attach(null);
	});
	// Rows new to the window build their thumbnail once scrolling pauses.
	let readyRows = $state.raw<ReadonlySet<string>>(new Set());
	const deferredRows = createDeferredRows(virtualWindow, (ready) => {
		readyRows = ready;
	});
	$effect(() => {
		deferredRows.sync(shouldVirtualize ? renderedSlides.map(({ slide }) => slide.id) : []);
	});
	$effect(() => () => {
		deferredRows.destroy();
		virtualWindow.destroy();
	});
	// A long deck turns virtual as the rest of it arrives, which is no reason to scroll.
	const isFollowDue = createRailFollow();
	$effect(() => {
		const index = current;
		const isDue = isFollowDue(index, itemHeight, railEl, deckLoad);
		// Focus stays on the current row, as in PowerPoint's thumbnail pane: read
		// before the reveal can drop the focused row, moved once the row renders.
		const keepFocus = railHasFocus(railEl);
		if (shouldVirtualize && isDue) {
			virtualWindow.reveal(index);
		}
		if (keepFocus) {
			void tick().then(() => focusCurrentRow(railEl));
		}
	});
	// A change of slides can remove the focused row (an undone New Slide): focus moves to the
	// current row rather than falling to the page, where the editor's shortcuts no longer reach.
	$effect(() => {
		void slides;
		if (railHasFocus(railEl)) {
			focusCurrentRow(railEl);
		}
	});

	function onDragStart(index: number, event: DragEvent): void {
		draggedIndex = index;
		event.dataTransfer?.setData('text/plain', String(index));
		if (event.dataTransfer) {
			event.dataTransfer.effectAllowed = 'move';
		}
	}

	function onDrop(index: number, event: DragEvent): void {
		event.preventDefault();
		if (draggedIndex !== null) {
			onmove?.(draggedIndex, index);
		}
		draggedIndex = null;
	}

	// Section header: right-click menu (shared command list) and inline rename.
	let sectionMenu = $state<{ x: number; y: number; sectionId: string } | null>(null);
	let renamingId = $state<string | null>(null);
	let renameValue = $state('');
	let renameInput = $state<HTMLInputElement>();

	$effect(() => {
		if (!editable) {
			railMenu.closeContextMenu();
			sectionMenu = null;
		}
	});

	function onSectionContextMenu(event: MouseEvent, sectionId: string): void {
		if (!editable) {
			return;
		}
		event.preventDefault();
		sectionMenu = { x: event.clientX, y: event.clientY, sectionId };
	}

	function startRename(sectionId: string, currentName: string): void {
		if (!editable) {
			return;
		}
		renamingId = sectionId;
		renameValue = currentName;
		queueMicrotask(() => {
			renameInput?.focus();
			renameInput?.select();
		});
	}

	function commitRename(): void {
		const id = renamingId;
		if (id === null) {
			return;
		}
		const name = renameValue.trim();
		renamingId = null;
		if (name.length > 0) {
			onsectionrename?.(id, name);
		}
	}

	function onRenameKeydown(event: KeyboardEvent): void {
		if (event.key === 'Enter') {
			event.preventDefault();
			commitRename();
		} else if (event.key === 'Escape') {
			event.preventDefault();
			renamingId = null;
		}
		event.stopPropagation();
	}

	function runSectionCommand(id: SectionContextMenuCommandId): void {
		const menu = sectionMenu;
		sectionMenu = null;
		const index = sectionGroups.findIndex((group) => group.section?.id === menu?.sectionId);
		const group = sectionGroups[index];
		if (!menu || !group?.section) {
			return;
		}
		switch (id) {
			case 'rename':
				startRename(menu.sectionId, group.section.name);
				break;
			case 'delete':
				onsectiondelete?.(menu.sectionId);
				break;
			case 'move-up':
				onsectionmove?.(menu.sectionId, 'up');
				break;
			case 'move-down':
				onsectionmove?.(menu.sectionId, 'down');
				break;
			case 'add-after':
				onaddsectionat?.(
					sectionAddAfterSlideIndex(
						group.slideIndexes[group.slideIndexes.length - 1],
						slides.length,
					),
				);
				break;
			default:
				break;
		}
	}
</script>

{#snippet thumbnail(slide: (typeof slides)[number], index: number)}
	<!--
		A slide the author hid is still LISTED here, because hiding only removes it
		from the show. Without a cue the rail gave a user no way to tell that a
		slide will be skipped, so it gets all three shared signals: the dim, the
		diagonal slash across its number (a shape, since colour alone is not an
		accessible signal), and a "Hidden" description that assistive tech
		announces after the unchanged "Go to slide {{n}}" name.
	-->
	{@const cue = hiddenSlideCue(slide.hidden, 'rail', index)}
	{@const unread = unreadSlideCue(read.current.unreadBySlide[index], 'rail', index)}
	<button
		type="button"
		class="pptx-svelte-thumb"
		data-pptx-chrome="slide-row"
		class:pptx-svelte-thumb-active={index === current}
		class:pptx-svelte-thumb-selected={railMenu.isSelected(slide.id) && index !== current}
		aria-label={t('pptx.slidesPanel.goToSlide', { n: index + 1 })}
		aria-current={index === current ? 'true' : undefined}
		aria-describedby={describedBy(cue.labelId, unread.labelId)}
		data-pptx-slide-unread={unread.marker}
		data-pptx-slide-hidden={cue.marker}
		draggable={editable}
		class:pptx-svelte-thumb-dragging={draggedIndex === index}
		class:pptx-svelte-thumb-drop-target={draggedIndex !== null && draggedIndex !== index}
		onclick={(event) => onThumbClick(event, index)}
		oncontextmenu={(event) => onThumbContextMenu(event, index)}
		data-pptx-touch-press={editable ? 'menu' : undefined}
		ondragstart={(event) => onDragStart(index, event)}
		ondragend={() => {
			draggedIndex = null;
		}}
		ondragover={editable ? (event) => event.preventDefault() : undefined}
		ondrop={editable ? (event) => onDrop(index, event) : undefined}
	>
		{#if unread.unread}
			<span id={unread.labelId} class={UNREAD_LABEL_CLASS}>{t(UNREAD_SLIDE_LABEL_KEY)}</span>
		{/if}
		<span
			class="pptx-svelte-thumb-number"
			data-pptx-chrome="slide-number"
			style={cue.hidden ? `background-image: ${HIDDEN_SLIDE_SLASH_GRADIENT}` : undefined}
		>
			{index + 1}
		</span>
		<span
			class="pptx-svelte-thumb-frame"
			data-pptx-chrome="slide-frame"
			style={`width: ${THUMB_WIDTH}px; height: ${thumbHeight}px`}
		>
			<span
				class="pptx-svelte-thumb-stage"
				style={cue.hidden ? `opacity: ${HIDDEN_SLIDE_DIM_OPACITY}` : undefined}
			>
				{#if !shouldVirtualize || readyRows.has(slide.id)}
					<SlideStage {slide} {canvasSize} {mediaDataUrls} scale={thumbScale} />
				{/if}
			</span>
			{#if cue.hidden}
				<span class="pptx-svelte-thumb-hidden" id={cue.labelId}>
					<EyeOff size={12} aria-hidden="true" />
					<span class="pptx-svelte-sr-only">{t(HIDDEN_SLIDE_LABEL_KEY)}</span>
				</span>
			{/if}
		</span>
	</button>
{/snippet}

<!-- svelte-ignore a11y_no_noninteractive_element_interactions -- Enter here only catches the keydown bubbled up from a focused (interactive) thumbnail button -->
<nav
	data-pptx-chrome="slides"
	style={`width:${fullWidth ? '100%' : `${EDITOR_SLIDE_RAIL_WIDTH}px`}`}
	class="pptx-svelte-thumbs"
	aria-label={t('pptx.sections.slides')}
	onkeydown={onRailKeydown}
>
	<div bind:this={railEl} class="pptx-svelte-thumbs-scroll" data-pptx-chrome="slide-list">
		{#if hasSections}
			{#each sectionGroups as group, groupIndex (group.section?.id ?? 'ungrouped')}
				<section class="pptx-svelte-section" data-section-id={group.section?.id}>
					<header
						class="pptx-svelte-section-header"
						data-pptx-chrome="section-header"
						data-pptx-touch-press="menu dblclick"
						oncontextmenu={(event) =>
							group.section && onSectionContextMenu(event, group.section.id)
						}
					>
						<button
							type="button"
							class="pptx-svelte-section-toggle"
							onclick={() => group.section && onsectiontoggle?.(group.section.id)}
							ondblclick={() => group.section && startRename(group.section.id, group.section.name)}
							aria-expanded={!group.section?.collapsed}
						>
							<span class="pptx-svelte-section-caret" class:is-collapsed={group.section?.collapsed}>
								<ChevronDown size={12} aria-hidden="true" />
							</span>
							<!-- `p15:sectionPr/@clr`: parsed and round-tripped by core, but
						     shown by React alone until this. -->
							{#if group.section?.color}
								<span
									class="pptx-svelte-section-color"
									data-pptx-section-color={group.section.color}
									style:background-color={cssPaint(group.section.color)}
								></span>
							{/if}
							{#if group.section && renamingId === group.section.id}
								<input
									bind:this={renameInput}
									class="pptx-svelte-section-rename"
									type="text"
									bind:value={renameValue}
									onkeydown={onRenameKeydown}
									onclick={(event) => event.stopPropagation()}
									onblur={commitRename}
								/>
							{:else}
								<strong>{group.section?.name ?? t('pptx.slides.ungroupedSlides')}</strong>
								<small>{group.slides.length}</small>
							{/if}
						</button>
					</header>
					{#if !group.section?.collapsed}
						<div class="pptx-svelte-section-slides">
							{#each group.slides as slide, offset (slide.id)}
								{@render thumbnail(slide, group.slideIndexes[offset])}
							{/each}
						</div>
					{/if}
				</section>
			{/each}
		{:else}
			<div
				class="pptx-svelte-thumbs-space"
				data-virtualized={shouldVirtualize ? 'true' : undefined}
				style={shouldVirtualize ? `height:${virtualRange.totalHeight}px` : undefined}
			>
				<div
					class="pptx-svelte-thumbs-window"
					data-pptx-chrome="slide-window"
					role={shouldVirtualize ? 'list' : undefined}
					style={
						shouldVirtualize
							? `position:absolute;inset-inline:0;top:${virtualRange.offsetY}px`
							: undefined
					}
				>
					<!-- The window holds only some rows, so each says where it sits in the deck. -->
					{#each renderedSlides as { slide, index } (slide.id)}
						<div
							role={shouldVirtualize ? 'listitem' : undefined}
							aria-setsize={shouldVirtualize ? slides.length : undefined}
							aria-posinset={shouldVirtualize ? index + 1 : undefined}
						>
							{@render thumbnail(slide, index)}
						</div>
					{/each}
				</div>
			</div>
		{/if}
	</div>
	{#if editable && onaddslide}
		<!-- React SlidesPaneSidebar parity: "+ Add Slide" pinned below the list. -->
		<div class="pptx-svelte-thumbs-add" data-pptx-chrome="slide-footer">
			<button type="button" onclick={onaddslide}>
				<svg viewBox="0 0 16 16" aria-hidden="true">
					<path
						d="M8 3.5v9M3.5 8h9"
						fill="none"
						stroke="currentColor"
						stroke-width="1.4"
						stroke-linecap="round"
					/>
				</svg>
				{t('pptx.sections.addSlide')}
			</button>
		</div>
	{/if}
</nav>

{#if sectionMenu}
	<SectionContextMenu
		x={sectionMenu.x}
		y={sectionMenu.y}
		sectionIndex={sectionGroups
			.filter((group) => group.section)
			.findIndex((group) => group.section?.id === sectionMenu?.sectionId)}
		totalSections={sectionGroups.filter((group) => group.section).length}
		onrun={runSectionCommand}
		onclose={() => (sectionMenu = null)}
	/>
{/if}

{#if railMenu.contextMenu}
	<ThumbnailContextMenu
		menu={railMenu}
		{slides}
		actions={{
			addSlideAfter: onaddslideafter,
			duplicateSlides: onduplicateslides,
			deleteSlides: ondeleteslides,
			openLayoutForSlide: onopenlayoutforslide,
			toggleHideSlides: ontogglehideslides,
			addSectionAt: onaddsectionat,
		}}
	/>
{/if}
