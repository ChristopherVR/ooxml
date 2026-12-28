<script lang="ts" module>
	export { getOfficeDefaults, setOfficeDefaults } from './svelte';
</script>

<script lang="ts">
	import { untrack } from 'svelte';
	import type { CloudOpenedFile } from 'ooxml-core/embedding';
	import {
		createSpreadsheetEditorState,
		deferredHandle,
		getOfficeDefaults,
		handlersWithin,
		mountEditor,
		resolveDefaults,
		type SpreadsheetEditorState,
		svelteEditorOptions,
		type EditorBinding,
		type EditorEventHandlers,
		type EditorOptions,
		type EditorProps,
		type EditorHandle,
	} from './svelte';
	type Props = EditorProps & {
		onworkbookchange?: EditorEventHandlers['workbook-change'];
		onload?: EditorEventHandlers['workbook-load'];
		onworkbookerror?: EditorEventHandlers['workbook-error'];
		/** The standard name for `onworkbookerror`. */
		onerror?: ((error: Error) => void) | undefined;
		onselectionchange?: EditorEventHandlers['selection-change'];
		ondirtychange?: EditorEventHandlers['dirty-change'];
		onreadonlychange?: EditorEventHandlers['readonly-change'];
		onmodechange?: EditorEventHandlers['mode-change'];
		onzoomchange?: EditorEventHandlers['zoom-change'];
		onfilecommand?: EditorEventHandlers['file-command'];
		onworkbookwarning?: EditorEventHandlers['workbook-warning'];
		onribbonaction?: EditorEventHandlers['ribbon-action'];
		onribboncustomize?: EditorEventHandlers['ribbon-customize'];
		onsheetchange?: EditorEventHandlers['sheet-change'];
		onribbonaddin?: EditorEventHandlers['office-ribbon-add-in'];
		oncollaborationchange?: EditorEventHandlers['collaboration-change'];
		onlivestatus?: EditorEventHandlers['live-status'];
		onready?: EditorEventHandlers['ready'];
		/** Class and inline style of the host `<div>`, as `className`/`class` on the other bindings. */
		class?: string;
		style?: string;
	};
	let {
		workbook,
		bytes,
		src,
		fileName,
		readOnly = false,
		locale,
		theme,
		authorName = 'Author',
		validateReplace = false,
		showToolbar = true,
		showFormulaBar = true,
		hiddenActions = [],
		ribbonAddIns,
		themeColors,
		collaboration,
		customization,
		storage,
		fileProviders,
		imageProvider,
		googleFonts,
		fonts,
		limits,
		onworkbookchange,
		onload,
		onworkbookerror,
		onerror,
		onselectionchange,
		ondirtychange,
		onreadonlychange,
		onmodechange,
		onzoomchange,
		onfilecommand,
		onworkbookwarning,
		onribbonaction,
		onribboncustomize,
		onsheetchange,
		onribbonaddin,
		oncollaborationchange,
		onlivestatus,
		onready,
		class: className,
		style,
	}: Props = $props();
	// `setOfficeDefaults` of a component above fills `locale`, `theme` and `themeColors` left unset.
	const defaults = getOfficeDefaults();
	let binding: EditorBinding | undefined;
	const handle = deferredHandle(() => binding);
	// Live `element` and `dirty`, the same handle vocabulary as the other frameworks (`EDITOR_HANDLE_KEYS`).
	let mountedElement = $state.raw<EditorHandle['element'] | undefined>();
	let dirtyState = $state(false);
	let liveState = $state.raw<SpreadsheetEditorState | null>(null);
	let stopState: (() => void) | undefined;
	const element = $derived(mountedElement);
	const dirty = $derived(dirtyState);
	/** The editor's state (`dirty`, `mode`, `zoom`, `activeSheet`, `selection`, `canUndo`, ...); `null` until mounted. */
	const editorState = $derived(liveState);
	// An editor being removed still reports changes; Svelte refuses `$state` writes then, unless untracked.
	const untracked = handlersWithin(untrack);
	function attach(host: HTMLElement, options: Props) {
		// Callback props are the lower-case options (`onworkbookchange`); `dirty` is tracked on the way.
		const tracked = (value: Props): EditorOptions =>
			untracked({
				...svelteEditorOptions(value),
				onDirtyChange: (next: boolean) => {
					dirtyState = next;
					value.ondirtychange?.(next);
				},
			});
		binding = mountEditor(host, tracked(options));
		mountedElement = binding.element;
		dirtyState = binding.dirty;
		const source = createSpreadsheetEditorState(binding);
		const stop = source.subscribe((value) =>
			untrack(() => {
				liveState = value;
			}),
		);
		stopState = () => {
			stop();
			source.dispose();
			liveState = null;
		};
		return {
			update(next: Props) {
				binding?.update(tracked(next));
			},
			destroy() {
				stopState?.();
				stopState = undefined;
				binding?.destroy();
				binding = undefined;
				mountedElement = undefined;
				dirtyState = false;
			},
		};
	}
	export function load(input: Uint8Array | ArrayBuffer, name?: string) {
		return handle.load(input, name);
	}
	export function newWorkbook() {
		handle.newWorkbook();
	}
	export function save() {
		return handle.save();
	}
	export function saveBytes(format?: 'xlsx' | 'csv' | 'ods') {
		return handle.saveBytes(format);
	}
	export function download(name?: string) {
		return handle.download(name);
	}
	export function openCloudFile(file: CloudOpenedFile) {
		return handle.openCloudFile(file);
	}
	export function markClean() {
		handle.markClean();
		dirtyState = handle.dirty;
	}
	export function select(ref: string) {
		handle.select(ref);
	}
	export function getSelection() {
		return handle.getSelection();
	}
	export function setActiveSheet(index: number) {
		handle.setActiveSheet(index);
	}
	export function getActiveSheet() {
		return handle.getActiveSheet();
	}
	export function share() {
		handle.share();
	}
	export function setLiveEnabled(isEnabled: boolean) {
		handle.setLiveEnabled(isEnabled);
	}
	export function undo() {
		handle.undo();
	}
	export function redo() {
		handle.redo();
	}
	export function canUndo() {
		return handle.canUndo();
	}
	export function canRedo() {
		return handle.canRedo();
	}
	export function getZoom() {
		return handle.getZoom();
	}
	export function setZoom(percent: number) {
		handle.setZoom(percent);
	}
	export function getMode() {
		return handle.getMode();
	}
	export function setMode(mode: ReturnType<EditorHandle['getMode']>) {
		handle.setMode(mode);
	}
	/** @deprecated Read the dirty property instead. */
	export function isDirty() {
		return handle.dirty;
	}
	/** @deprecated Read the element property instead. */
	export function getElement() {
		return binding?.element;
	}
	export { element, dirty, editorState };
</script>

<div
	class={className}
	{style}
	use:attach={resolveDefaults(
		{
			workbook,
			bytes,
			src,
			fileName,
			readOnly,
			locale,
			theme,
			authorName,
			validateReplace,
			showToolbar,
			showFormulaBar,
			hiddenActions,
			ribbonAddIns,
			themeColors,
			collaboration,
			customization,
			storage,
			fileProviders,
			imageProvider,
			googleFonts,
			fonts,
			limits,
			onworkbookchange,
			onload,
			onworkbookerror,
			onerror,
			onselectionchange,
			ondirtychange,
			onreadonlychange,
			onmodechange,
			onzoomchange,
			onfilecommand,
			onworkbookwarning,
			onribbonaction,
			onribboncustomize,
			onsheetchange,
			onribbonaddin,
			oncollaborationchange,
			onlivestatus,
			onready,
		},
		defaults(),
	)}
></div>
