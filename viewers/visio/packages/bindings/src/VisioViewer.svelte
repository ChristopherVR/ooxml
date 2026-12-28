<script lang="ts">
	import type { CloudOpenedFile } from 'ooxml-core/embedding';
	import type { CreateVsdxOptions } from './common';
	import { untrack } from 'svelte';
	import { createBindingController } from 'ooxml-ui/bindings';
	import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
	import { getOfficeDefaults } from './svelte-features';
	import { handlersWithin, readableState } from 'ooxml-ui/bindings/element-state';
	import type { VisioViewerElement } from 'ooxml-ui/visio';
	import {
		mountFrameworkViewer,
		viewerOptions,
		VIEWER_CONTRACT,
		VIEWER_HANDLE_OPTIONS,
		VISIO_DEFAULT_RULES,
		type FrameworkViewerOptions,
		type ViewerHandle,
		type ViewerState,
		type MountedViewer,
		type ViewerProps,
		type VsdxSource,
		type VisioEdit,
		type VisioShapeSelection,
		type SvgExportOptions,
		type CurrentPagePrintSnapshotOptions,
	} from './common';
	type Props = ViewerProps & { class?: string; style?: string; 'aria-label'?: string };
	let {
		document,
		pageIndex,
		zoom,
		showToolbar,
		canEdit,
		readOnly,
		locale,
		ribbonAddIns,
		collaboration,
		customization,
		storage,
		fileProviders,
		fonts,
		limits,
		theme,
		themeColors,
		events,
		onReady,
		onLoad,
		onError,
		onDirtyChange,
		onModeChange,
		onZoomChange,
		onSelectionChange,
		class: className,
		style,
		'aria-label': ariaLabel,
	}: Props = $props();
	// Theme, colours and locale the props leave out come from `setOfficeDefaults`, when a parent called it.
	const defaults = getOfficeDefaults();
	const options = $derived(
		resolveDefaults(
			{
				document,
				pageIndex,
				zoom,
				showToolbar,
				canEdit,
				readOnly,
				locale,
				ribbonAddIns,
				collaboration,
				customization,
				storage,
				fileProviders,
				fonts,
				limits,
				theme,
				themeColors,
				events,
				onReady,
				onLoad,
				onError,
				onDirtyChange,
				onModeChange,
				onZoomChange,
				onSelectionChange,
			} satisfies Required<ViewerProps>,
			defaults(),
			VISIO_DEFAULT_RULES,
		),
	);
	// The shared kit's controller: one handle and one state store for the component's whole life.
	const controller = createBindingController<
		FrameworkViewerOptions,
		ViewerHandle,
		MountedViewer,
		VisioViewerElement,
		ViewerState
	>({
		handle: VIEWER_CONTRACT.handle,
		handleOptions: VIEWER_HANDLE_OPTIONS,
		mount: mountFrameworkViewer,
		contract: VIEWER_CONTRACT,
	});
	const handle = controller.handle;
	// Subscribers made before mount still see updates; the snapshot is null while unmounted.
	const state = readableState<ViewerState>(controller.state, untrack);
	// A viewer being removed still reports changes; Svelte refuses a callback's `$state` writes then, unless untracked.
	const untracked = handlersWithin(untrack);
	function frameworkOptions(props: ViewerProps): FrameworkViewerOptions {
		const own = viewerOptions(props);
		return { ...untracked(own), events: untracked(own.events ?? {}, () => true) };
	}
	function attach(host: HTMLElement, props: ViewerProps) {
		controller.mount(host, frameworkOptions(props));
		return {
			update(next: ViewerProps) {
				controller.update(frameworkOptions(next));
			},
			destroy() {
				controller.destroy();
			},
		};
	}
	/** Reactive viewer state as a Svelte store: `const state = viewer.getState()`, then `$state`. */
	export function getState() {
		return state;
	}
	export function getHandle() {
		return handle;
	}
	export function load(source: VsdxSource, fileName?: string) {
		return handle.load(source, fileName);
	}
	export function createBlankDrawing(blankOptions?: CreateVsdxOptions) {
		return handle.createBlankDrawing(blankOptions);
	}
	export function openCloudFile(file: CloudOpenedFile) {
		return handle.openCloudFile(file);
	}
	export function setLiveEnabled(isEnabled: boolean) {
		return handle.setLiveEnabled(isEnabled);
	}
	export function applyEdits(edits: readonly VisioEdit[]) {
		return handle.applyEdits(edits);
	}
	export function selectShapes(shapes: readonly VisioShapeSelection[]) {
		handle.selectShapes(shapes);
	}
	export function selectAll() {
		handle.selectAll();
	}
	export function clearSelection() {
		handle.clearSelection();
	}
	export function duplicateSelection() {
		return handle.duplicateSelection();
	}
	export function copySelection() {
		return handle.copySelection();
	}
	export function cutSelection() {
		return handle.cutSelection();
	}
	export function pasteSelection() {
		return handle.pasteSelection();
	}
	export function replacePlainText(pageId: string, shapeId: string, text: string) {
		return handle.replacePlainText(pageId, shapeId, text);
	}
	export function undo() {
		return handle.undo();
	}
	export function redo() {
		return handle.redo();
	}
	export function cancelEdit() {
		handle.cancelEdit();
	}
	export function exportVsdx() {
		return handle.exportVsdx();
	}
	export function saveDrawing() {
		return handle.saveDrawing();
	}
	export function fit() {
		handle.fit();
	}
	export function setLayerVisibility(pageId: string, layerId: string, visible: boolean | null) {
		handle.setLayerVisibility(pageId, layerId, visible);
	}
	export function resetLayerVisibility(pageId?: string) {
		handle.resetLayerVisibility(pageId);
	}
	export function exportSvg(svgOptions?: SvgExportOptions) {
		return handle.exportSvg(svgOptions);
	}
	export function createPrintSnapshot(printOptions?: CurrentPagePrintSnapshotOptions) {
		return handle.createPrintSnapshot(printOptions);
	}
</script>

<div class={className} {style} aria-label={ariaLabel} use:attach={options}></div>
