import { contractOptions } from 'ooxml-ui/bindings';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { createEditorAssistant } from 'ooxml-ui/bindings/assistant/solid';
import { createEditorCollaboration } from 'ooxml-ui/bindings/collaboration/solid';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
import { createBindingState, createSolidBinding } from 'ooxml-ui/bindings/solid';
import type { Accessor } from 'solid-js';
import type { XlsxCollaborationOptions } from 'xlsx-web-component';
import type { EditorBinding, EditorHandle, EditorOptions, SpreadsheetEditorState } from './index';
import { EDITOR_CALLBACKS, EDITOR_CONTRACT, mountEditor } from './index';

/**
 * Theme, colours and locale for every Office editor below, whatever its product; a prop on the
 * editor wins. `useOfficeDefaults` reads them as an accessor.
 */
export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
/** The state of a bridge shared by several editors, for a chat panel that holds no editor. */
export { createAssistantBridgeState } from 'ooxml-ui/bindings/assistant/solid';

export interface SpreadsheetEditorProps extends EditorOptions {
	class?: string;
	/** Receives the handle after mount. Its calls throw "not mounted" once the editor unmounts. */
	editorRef?: (handle: EditorHandle) => void;
}

/** Solid lifecycle adapter over the shared editor binding. */
export const SpreadsheetEditor = withOfficeDefaults(
	createSolidBinding<
		SpreadsheetEditorProps,
		EditorHandle,
		EditorOptions,
		EditorBinding,
		EditorHandle['element'],
		SpreadsheetEditorState
	>({
		handle: EDITOR_CONTRACT.handle,
		mount: mountEditor,
		contract: EDITOR_CONTRACT,
		options: (props) => contractOptions(EDITOR_CONTRACT, props, undefined, EDITOR_CALLBACKS),
	}),
);

/**
 * The editor's state as an accessor, from the handle `editorRef` delivered (keep it in a signal):
 * `null` until then and after unmount. Call it inside a component or root.
 */
export function createSpreadsheetEditorState(
	handle: Accessor<EditorHandle | undefined>,
): Accessor<SpreadsheetEditorState | null> {
	return createBindingState<SpreadsheetEditorState>(handle);
}

/**
 * Collaboration for the host's own Share button, status and people list: a `state` accessor for
 * the editor whose handle `editorRef` delivered, with `join`, `leave` and `reconnect`. `join` waits
 * for the editor, a remounted editor joins again, and disposing the calling component does not
 * leave the room. The `collaboration` prop wins over `join`.
 */
export const createExcelCollaboration = (handle: Accessor<EditorHandle | undefined>) =>
	createEditorCollaboration<XlsxCollaborationOptions>(handle);

/**
 * Bring your own assistant for the editor whose handle `editorRef` delivered: send `describe()` to
 * your model, hand its tool calls to `call()` and show `state().pending` for a person to `approve`
 * or `reject`. `options` is an accessor, so it may read signals. Disposing the calling component
 * rejects what is pending. An approved edit opens the changed workbook, so undo history and
 * selection are lost.
 */
export const createExcelAssistant = (
	handle: Accessor<EditorHandle | undefined>,
	options?: Accessor<EditorAssistantOptions>,
) => createEditorAssistant('xlsx', handle, options);
