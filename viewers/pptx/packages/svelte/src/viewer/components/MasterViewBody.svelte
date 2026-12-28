<script lang="ts">
	import { masterViewPageSize, masterViewPageSlide } from 'ooxml-ui/pptx';
	import type { CanvasSize } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import type { EditorController } from '../editor/editor-controller.svelte';
	import type { EditorState } from '../editor/editor-state.svelte';
	import EditorLayer from './EditorLayer.svelte';
	import InkDrawingOverlay from './InkDrawingOverlay.svelte';
	import InspectorPanel from './inspector/InspectorPanel.svelte';
	import MasterViewSidebar from './MasterViewSidebar.svelte';
	import SlideStage from './SlideStage.svelte';

	const {
		editor,
		controller,
		canvasSize,
		notesCanvasSize,
		mediaDataUrls,
		onstageholder,
		onscalechange,
	}: {
		editor: EditorState;
		controller: EditorController;
		canvasSize: CanvasSize;
		notesCanvasSize?: CanvasSize;
		mediaDataUrls: Map<string, string>;
		onstageholder: (element: HTMLDivElement | null) => void;
		onscalechange: (scale: number) => void;
	} = $props();
	const t = useTranslator();
	const target = $derived(
		editor.masterViewTarget ?? { tab: 'slides' as const, masterIndex: 0, layoutIndex: null },
	);
	const sizes = $derived({ slide: canvasSize, notes: notesCanvasSize });
	const activeCanvasSize = $derived(masterViewPageSize(target.tab, sizes));
	const activeSlide = $derived(masterViewPageSlide(editor, target, sizes));
	const stageLabel = $derived(
		t(
			target.tab === 'notes'
				? 'pptx.master.notesMasterTitle'
				: target.tab === 'handout'
					? 'pptx.master.handoutMasterTitle'
					: 'pptx.mode.masterView',
		),
	);
	$effect(() => editor.masterOps.ensurePart(notesCanvasSize));
	// eslint-disable-next-line prefer-const
	let viewportWidth = $state(0);
	// eslint-disable-next-line prefer-const
	let viewportHeight = $state(0);
	const scale = $derived(
		Math.max(
			0.05,
			Math.min(
				(viewportWidth - 48) / activeCanvasSize.width,
				(viewportHeight - 48) / activeCanvasSize.height,
			),
		),
	);
	$effect(() => onscalechange(scale));

	function attach(node: HTMLDivElement) {
		onstageholder(node);
		return { destroy: () => onstageholder(null) };
	}
</script>

<div class="workspace pptx-svelte-master-workspace">
	<MasterViewSidebar {editor} {canvasSize} {mediaDataUrls} />
	<main
		class="canvas pptx-svelte-master-canvas"
		bind:clientWidth={viewportWidth}
		bind:clientHeight={viewportHeight}
		aria-label={t('pptx.mode.masterView')}
	>
		{#if activeSlide}
			<div
				use:attach
				class="stage"
				role="application"
				aria-label={stageLabel}
				style={`width:${activeCanvasSize.width * scale}px;height:${activeCanvasSize.height * scale}px`}
				onpointerdown={controller.onStagePointerDown}
				onpointermove={controller.onStagePointerMove}
				ondblclick={controller.onStageDblClick}
				oncontextmenu={controller.onStageContextMenu}
			>
				<SlideStage
					slide={activeSlide}
					canvasSize={activeCanvasSize}
					{mediaDataUrls}
					{scale}
					interactive
					editTemplateMode
					editable
				/>
				<EditorLayer {controller} {scale} />
				<InkDrawingOverlay ink={editor.inkOps} canvasSize={activeCanvasSize} />
			</div>
		{/if}
	</main>
	<InspectorPanel {editor} />
</div>

<style>
	.workspace {
		display: flex;
		flex: 1;
		min-height: 0;
		background: var(--pptx-background, var(--office-background, #ffffff));
	}
	.canvas {
		display: flex;
		flex: 1;
		min-width: 0;
		min-height: 0;
		overflow: hidden;
	}
	.stage {
		position: relative;
		margin: auto;
		overflow: hidden;
		background: #fff;
		box-shadow: 0 5px 30px #0008;
	}
</style>
