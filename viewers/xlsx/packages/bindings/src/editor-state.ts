// The editor state every framework's state accessor reads (`useSpreadsheetEditorState`, the
// Vue composable, the Solid accessor, Angular's `state` signal, Svelte's `state`).
import type { XlsxEditorElement, XlsxEditorMode } from 'xlsx-web-component';

/**
 * The editor's reactive state, read by every framework's state accessor
 * (`useSpreadsheetEditorState` and its counterparts). A new object only when a value changed.
 */
export interface SpreadsheetEditorState {
	/** Unsaved changes since the last load, save or `markClean()`. */
	dirty: boolean;
	/** The effective read-only state (the host's switch, a `viewer` role or `capabilities.edit`). */
	readOnly: boolean;
	mode: XlsxEditorMode;
	/** The shown sheet's zoom, in percent. */
	zoom: number;
	activeSheet: number;
	/** The selection as A1 text. */
	selection: string;
	/** A file is being opened. */
	loading: boolean;
	canUndo: boolean;
	canRedo: boolean;
	fileName: string;
}

/** Reads the state; a method missing on an older element reads its default. */
export function readEditorState(element: XlsxEditorElement): SpreadsheetEditorState {
	const call = <T>(read: () => T, fallback: T): T => {
		try {
			return read();
		} catch {
			return fallback;
		}
	};
	return {
		dirty: element.dirty,
		readOnly: element.readOnly,
		mode: element.readOnly ? 'view' : 'edit',
		zoom: call(() => element.zoom ?? 100, 100),
		activeSheet: element.activeSheet,
		selection: call(() => element.getSelection(), ''),
		loading: element.loading,
		canUndo: call(() => element.canUndo?.() ?? false, false),
		canRedo: call(() => element.canRedo?.() ?? false, false),
		fileName: element.fileName,
	};
}
