<script module lang="ts">
	import { getContext, setContext, untrack } from 'svelte';
	import { svelteDefaults } from './index';
	// Theme, colours and locale for every Office component below: a host's layout component calls
	// `setOfficeDefaults(() => ({ theme, locale }))` while it initialises.
	export const { setOfficeDefaults, getOfficeDefaults } = svelteDefaults({
		getContext,
		setContext,
	});
</script>

<script lang="ts">
	import type { CloudOpenedFile } from 'ooxml-core/embedding';
	import type { DocumentView, DocxEditorMode } from './index';
	import {
		createBindingController,
		EDITOR_CONTRACT,
		handlersWithin,
		mountEditorBinding,
		readableState,
		resolveDefaults,
		svelteEditorOptions,
		type EditorBinding,
		type EditorEventHandlers,
		type EditorHandle,
		type EditorLifecycleOptions,
		type EditorOptions,
		type EditorProps,
		type WordEditorState,
	} from './index';
	type Props = EditorProps & {
		ondocumentchange?: EditorEventHandlers['document-change'];
		ondocumenterror?: EditorEventHandlers['document-error'];
		ondocumentwarning?: EditorEventHandlers['document-warning'];
		onpagechange?: EditorEventHandlers['page-change'];
		ondirtychange?: EditorEventHandlers['dirty-change'];
		onfilecommand?: EditorEventHandlers['file-command'];
		onreadonlychange?: EditorEventHandlers['readonly-change'];
		onribbonaction?: EditorEventHandlers['ribbon-action'];
		onribboncustomize?: EditorEventHandlers['ribbon-customize'];
		onribbonaddin?: EditorEventHandlers['office-ribbon-add-in'];
		oncollaborationchange?: EditorEventHandlers['collaboration-change'];
		onfieldselect?: EditorEventHandlers['field-select'];
		onselectionchange?: EditorEventHandlers['selection-change'];
		ondocumentload?: EditorEventHandlers['document-load'];
		onlivestatus?: EditorEventHandlers['live-status'];
		onzoomchange?: EditorEventHandlers['zoom-change'];
		onmodechange?: EditorEventHandlers['mode-change'];
		onready?: EditorLifecycleOptions['onReady'];
		onload?: EditorLifecycleOptions['onLoad'];
		onerror?: EditorLifecycleOptions['onError'];
	};
	let {
		documentModel,
		fileName,
		reviewAuthor,
		reviewDisplay,
		themeColors,
		readOnly = false,
		locale,
		theme,
		showThumbnails = false,
		atomicFields = false,
		highlightEditableControls = false,
		contentLockAllowsFormatting = false,
		fieldShading = 'never',
		decorations = [],
		readAloud,
		showToolbar = true,
		hiddenActions = [],
		ribbonAddIns,
		collaboration,
		customization,
		storage,
		fileProviders,
		onlineVideoHosts,
		onlineVideoSearch,
		buildingBlocksStore,
		fieldFileSource,
		documentSigner,
		fonts,
		clockDefaults,
		limits,
		ondocumentchange,
		ondocumenterror,
		ondocumentwarning,
		onpagechange,
		ondirtychange,
		onfilecommand,
		onreadonlychange,
		onribbonaction,
		onribboncustomize,
		onribbonaddin,
		oncollaborationchange,
		onfieldselect,
		onselectionchange,
		ondocumentload,
		onlivestatus,
		onzoomchange,
		onmodechange,
		onready,
		onload,
		onerror,
	}: Props = $props();
	// The page's defaults; a prop the host sets wins over them.
	const defaults = getOfficeDefaults();
	// One controller for the component's life: the handle, the state store and `onready`.
	const controller = createBindingController<
		EditorOptions,
		EditorHandle,
		EditorBinding,
		EditorHandle['element'],
		WordEditorState
	>({ handle: EDITOR_CONTRACT.handle, mount: mountEditorBinding, contract: EDITOR_CONTRACT });
	const handle = controller.handle;
	// Live `element` and `dirty`, the same handle vocabulary as the other frameworks (`EDITOR_HANDLE_KEYS`).
	let mountedElement = $state.raw<EditorHandle['element'] | undefined>();
	let dirtyState = $state(false);
	const element = $derived(mountedElement);
	const dirty = $derived(dirtyState);
	// An editor being removed still reports changes; Svelte refuses a callback's `$state` writes then, unless untracked.
	const untracked = handlersWithin(untrack);
	function attach(host: HTMLElement, options: Props) {
		// Callback props are the lower-case options (`ondocumentchange`); `dirty` is tracked on the way.
		const tracked = (value: Props): EditorOptions =>
			untracked({
				...svelteEditorOptions(value),
				onDirtyChange: (next: boolean) => {
					dirtyState = next;
					value.ondirtychange?.(next);
				},
			});
		const binding = controller.mount(host, tracked(options));
		mountedElement = binding.element;
		dirtyState = binding.dirty;
		return {
			update(next: Props) {
				controller.update(tracked(next));
			},
			destroy() {
				controller.destroy();
				mountedElement = undefined;
				dirtyState = false;
			},
		};
	}
	export function load(input: Uint8Array | ArrayBuffer) {
		return handle.load(input);
	}
	export function save() {
		return handle.save();
	}
	export function download(fileName?: string) {
		return handle.download(fileName);
	}
	export function openCloudFile(file: CloudOpenedFile) {
		return handle.openCloudFile(file);
	}
	export function setLiveEnabled(isEnabled: boolean) {
		handle.setLiveEnabled(isEnabled);
	}
	export function markClean() {
		handle.markClean();
		dirtyState = handle.dirty;
	}
	export function getPage() {
		return handle.getPage();
	}
	export function getPageCount() {
		return handle.getPageCount();
	}
	export function goToPage(page: number) {
		return handle.goToPage(page);
	}
	export function nextPage() {
		return handle.nextPage();
	}
	export function previousPage() {
		return handle.previousPage();
	}
	export function getZoom() {
		return handle.getZoom();
	}
	export function setZoom(percent: number) {
		return handle.setZoom(percent);
	}
	export function zoomIn() {
		return handle.zoomIn();
	}
	export function zoomOut() {
		return handle.zoomOut();
	}
	export function undo() {
		return handle.undo();
	}
	export function redo() {
		return handle.redo();
	}
	export function canUndo() {
		return handle.canUndo();
	}
	export function canRedo() {
		return handle.canRedo();
	}
	export function getSelection() {
		return handle.getSelection();
	}
	export function getMode() {
		return handle.getMode();
	}
	export function setMode(mode: DocxEditorMode) {
		handle.setMode(mode);
	}
	export function getView() {
		return handle.getView();
	}
	export function setView(view: DocumentView) {
		return handle.setView(view);
	}
	/** The editor's reactive state as a Svelte store: `$state` in markup, `fromStore(...)` in runes. `null` while unmounted. */
	export function getState() {
		return readableState<WordEditorState>(controller.state, untrack);
	}
	/** @deprecated Read the dirty property instead; kept so existing callers keep working. */
	export function isDirty() {
		return handle.dirty;
	}
	export { element, dirty };
</script>

<div
	use:attach={resolveDefaults(
		{
			documentModel,
			fileName,
			reviewAuthor,
			reviewDisplay,
			themeColors,
			readOnly,
			locale,
			theme,
			showThumbnails,
			atomicFields,
			highlightEditableControls,
			contentLockAllowsFormatting,
			fieldShading,
			decorations,
			readAloud,
			showToolbar,
			hiddenActions,
			ribbonAddIns,
			collaboration,
			customization,
			storage,
			fileProviders,
			onlineVideoHosts,
			onlineVideoSearch,
			buildingBlocksStore,
			fieldFileSource,
			documentSigner,
			fonts,
			clockDefaults,
			limits,
			ondocumentchange,
			ondocumenterror,
			ondocumentwarning,
			onpagechange,
			ondirtychange,
			onfilecommand,
			onreadonlychange,
			onribbonaction,
			onribboncustomize,
			onribbonaddin,
			oncollaborationchange,
			onfieldselect,
			onselectionchange,
			ondocumentload,
			onlivestatus,
			onzoomchange,
			onmodechange,
			onready,
			onload,
			onerror,
		},
		defaults(),
	)}
></div>
