// The editor's reactive state: one snapshot every framework's state accessor returns, read from
// `<docx-editor>` and refreshed by the events that can change it.
import type {
	DocumentView,
	DocxCollaborationState,
	DocxEditorElement,
	DocxEditorMode,
	DocxSelectionRange,
} from 'docx-web-component';
import type { StateSpec } from 'ooxml-ui/bindings';
import type { EditorEventName } from './contract';

/**
 * The editor's reactive state, as every framework's state accessor returns it (`useWordEditorState`,
 * the Angular `state` signal, the Svelte `getState()` store...). One snapshot keeps its identity
 * until a value in it changes.
 */
export interface WordEditorState {
	/** A document is loading. */
	loading: boolean;
	/** Unsaved changes. */
	dirty: boolean;
	/** `view` while read-only for any reason. */
	mode: DocxEditorMode;
	/** The document view (`print`, `draft`...). */
	view: DocumentView;
	/** Zoom in percent. */
	zoom: number;
	/** Print Layout's page and page count; 1 without pages. */
	page: number;
	pageCount: number;
	canUndo: boolean;
	canRedo: boolean;
	/** The body selection in automation positions, or null. */
	selection: DocxSelectionRange | null;
	/** Who shares the document and whether it is synced. */
	collaboration: DocxCollaborationState;
	fileName: string;
}

/** Reads the state from the element; the events listed in `EDITOR_STATE_EVENTS` invalidate it. */
export function readEditorState(element: DocxEditorElement): WordEditorState {
	return {
		loading: element.loading,
		dirty: element.dirty,
		mode: element.getMode(),
		view: element.getView(),
		zoom: element.getZoom(),
		page: element.getPage(),
		pageCount: element.getPageCount(),
		canUndo: element.canUndo(),
		canRedo: element.canRedo(),
		selection: element.getSelectionRange(),
		collaboration: element.collaborationState,
		fileName: element.fileName,
	};
}
/** Element events after which the state may have changed. */
export const EDITOR_STATE_EVENTS = [
	'document-load',
	'document-change',
	'document-error',
	'dirty-change',
	'page-change',
	'zoom-change',
	'mode-change',
	'readonly-change',
	'selection-change',
	'collaboration-change',
] as const satisfies readonly EditorEventName[];
/**
 * How every adapter follows the editor's state. `editor-state-change` covers what no event names
 * (an edit's history, a selection in a header); equal snapshots compare by value, so a fresh
 * selection object with the same positions keeps the snapshot's identity.
 */
export const EDITOR_STATE: StateSpec<DocxEditorElement, WordEditorState> = {
	read: readEditorState,
	events: EDITOR_STATE_EVENTS,
	subscribe: (element, onChange) => element.subscribeEditorState(onChange),
	same: (a, b) => JSON.stringify(a) === JSON.stringify(b),
};
