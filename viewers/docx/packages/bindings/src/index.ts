import {
	registerDocxEditor,
	type DocxEditorElement,
	type SurfaceHostActions,
} from 'docx-web-component';
import type { DocumentModel } from 'docx-core';
import { bindElement } from 'ooxml-ui/bindings';
import { createElementState, type ElementState } from 'ooxml-ui/bindings/element-state';
import {
	EDITOR_CONTRACT,
	EDITOR_EVENT_NAMES,
	type EditorHandle,
	type EditorHandleKey,
	type EditorOptions,
} from './contract';
import { EDITOR_STATE, type WordEditorState } from './editor-state';

// The published `WordEditor.svelte` may name only this module (it becomes `./runtime.js`).
export type { DocumentView, DocxEditorMode } from 'docx-web-component';
export * from './contract';
export * from './editor-state';
// The kit's state and controller helpers the Svelte component and the runes module import here.
export { createBindingController, followStore, type StateStore } from 'ooxml-ui/bindings';
export {
	createElementState,
	readableState,
	type ElementState,
	type ReadableState,
} from 'ooxml-ui/bindings/element-state';

/**
 * The editor's reactive state for code that holds the element (vanilla, the web component, a
 * Svelte action): `current`, `subscribe` (a Svelte store) and `dispose()`.
 */
export function createWordEditorState(element: DocxEditorElement): ElementState<WordEditorState> {
	return createElementState(element, EDITOR_STATE);
}

/** The handle members that read or drive the element's pages, zoom, history and mode. */
export type EditorLifecycleKey = Exclude<
	EditorHandleKey,
	'element' | 'load' | 'save' | 'download' | 'markClean' | 'openCloudFile' | 'dirty'
>;
/** Those members, each calling the element at call time. */
export function elementLifecycle(
	element: DocxEditorElement,
): Pick<EditorHandle, EditorLifecycleKey> {
	return {
		getPage: () => element.getPage(),
		getPageCount: () => element.getPageCount(),
		goToPage: (page) => element.goToPage(page),
		nextPage: () => element.nextPage(),
		previousPage: () => element.previousPage(),
		getZoom: () => element.getZoom(),
		setZoom: (percent) => element.setZoom(percent),
		zoomIn: () => element.zoomIn(),
		zoomOut: () => element.zoomOut(),
		undo: () => element.undo(),
		redo: () => element.redo(),
		canUndo: () => element.canUndo(),
		canRedo: () => element.canRedo(),
		getSelection: () => element.getSelectionRange(),
		getMode: () => element.getMode(),
		setMode: (mode) => element.setMode(mode),
		getView: () => element.getView(),
		setView: (view) => element.setView(view),
	};
}

export interface EditorBinding extends EditorHandle {
	update(options: EditorOptions): void;
	destroy(): void;
}
/**
 * Mounts the editor and calls `onReady(binding)` once it is in the page. Vanilla's entry point;
 * the framework adapters mount through `mountEditorBinding` and a binding controller, which calls
 * `onReady` with their own handle.
 */
export function mountEditor(host: HTMLElement, initial: EditorOptions = {}): EditorBinding {
	const binding = mountEditorBinding(host, initial);
	initial.onReady?.(binding);
	return binding;
}

/** All framework adapters share property, event and lifecycle semantics here. */
export function mountEditorBinding(
	host: HTMLElement,
	initial: EditorOptions = {},
	surfaceOnly = false,
): EditorBinding {
	registerDocxEditor();
	const element = host.ownerDocument.createElement('docx-editor');
	if (surfaceOnly && typeof element.getToolbarProps !== 'function')
		throw new Error('Update ooxml-ui to use editor building blocks.');
	element.surfaceOnly = surfaceOnly;
	let options: EditorOptions = {};
	let lastInput: DocumentModel | undefined;
	let lastEmitted: DocumentModel | undefined;
	let destroyed = false;
	const bound = bindElement(element, EDITOR_CONTRACT, () => options, {
		// What the editor emitted is never assigned back when the parent echoes it as a prop.
		onEvent: (name, event) => {
			if (name === 'document-change') lastEmitted = event.detail as DocumentModel;
		},
	});
	const binding: EditorBinding = {
		element,
		update(next) {
			if (destroyed) return;
			options = next;
			// Every prop but the document model, in the contract's order (collaboration last).
			bound.update(next);
			if (
				next.documentModel &&
				next.documentModel !== lastInput &&
				next.documentModel !== lastEmitted
			) {
				element.documentModel = next.documentModel;
			}
			lastInput = next.documentModel;
		},
		load: (input) => element.load(input),
		save: () => element.save(),
		download: (fileName) => element.download(fileName),
		markClean: () => element.markClean(),
		openCloudFile: (file) => element.openCloudFile(file),
		get dirty() {
			return element.dirty;
		},
		...elementLifecycle(element),
		destroy() {
			if (destroyed) return;
			destroyed = true;
			// The collaboration listener stays until the room is left, so its "stopped" change reaches the host.
			bound.unlisten(EDITOR_EVENT_NAMES.filter((name) => name !== 'collaboration-change'));
			// Leave a room this binding joined: an unmounted editor must not keep editing the shared
			// document. A session the host started itself (startYjsCollaboration) stays the host's.
			if (bound.sent('collaboration')) element.stopCollaboration();
			bound.unlisten();
			element.remove();
		},
	};
	binding.update(initial);
	host.append(element);
	return binding;
}

/** Ribbon and chrome options that a surface, which draws none, would silently ignore. */
type RibbonOnlyOption =
	| 'showToolbar'
	| 'showThumbnails'
	| 'hiddenActions'
	| 'ribbonAddIns'
	| 'onRibbonAddIn';
/**
 * Framework-neutral composition API, shared by every adapter. Choose before mount. Ribbon-only
 * options are not part of it. The `onOpen...` callbacks are the host's own dialogs: a workflow
 * without its callback reports as not enabled.
 */
export interface SurfaceOptions extends Omit<EditorOptions, RibbonOnlyOption>, SurfaceHostActions {
	canEdit?: boolean | undefined;
}
export function mountEditorSurface(host: HTMLElement, initial: SurfaceOptions = {}) {
	const effective = (options: SurfaceOptions): EditorOptions => ({
		...options,
		readOnly: options.canEdit !== true || options.readOnly === true,
	});
	const actions = (options: SurfaceOptions): SurfaceHostActions => ({
		...(options.onOpenHyperlinkDialog && { onOpenHyperlinkDialog: options.onOpenHyperlinkDialog }),
		...(options.onOpenFindReplace && { onOpenFindReplace: options.onOpenFindReplace }),
		...(options.onOpenImagePicker && { onOpenImagePicker: options.onOpenImagePicker }),
	});
	const binding = mountEditorBinding(host, effective(initial), true);
	const update = binding.update;
	const applyActions = (options: SurfaceOptions) => {
		const next = actions(options);
		const current = binding.element.surfaceActions;
		const keys = new Set([
			...Object.keys(current),
			...Object.keys(next),
		] as (keyof SurfaceHostActions)[]);
		if ([...keys].some((key) => current[key] !== next[key])) binding.element.surfaceActions = next;
	};
	applyActions(initial);
	return Object.assign(binding, {
		update: (options: SurfaceOptions) => {
			update(effective(options));
			applyActions(options);
		},
		getToolbarProps: () => binding.element.getToolbarProps(),
		getNavigationProps: () => binding.element.getNavigationProps(),
		getStatusProps: () => binding.element.getStatusProps(),
		subscribe: (listener: () => void) => binding.element.subscribeEditorState(listener),
	});
}
