import { contractOptions } from 'ooxml-ui/bindings';
import { createBindingState, createSolidBinding } from 'ooxml-ui/bindings/solid';
import type { Accessor } from 'solid-js';
import type { EditorBinding, EditorHandle, EditorOptions, SpreadsheetEditorState } from './index';
import { EDITOR_CALLBACKS, EDITOR_CONTRACT, mountEditor } from './index';

export interface SpreadsheetEditorProps extends EditorOptions {
	class?: string;
	/** Receives the handle after mount. Its calls throw "not mounted" once the editor unmounts. */
	editorRef?: (handle: EditorHandle) => void;
}

/** Solid lifecycle adapter over the shared editor binding. */
export const SpreadsheetEditor = createSolidBinding<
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
});

/**
 * The editor's state as an accessor, from the handle `editorRef` delivered (keep it in a signal):
 * `null` until then and after unmount. Call it inside a component or root.
 */
export function createSpreadsheetEditorState(
	handle: Accessor<EditorHandle | undefined>,
): Accessor<SpreadsheetEditorState | null> {
	return createBindingState<SpreadsheetEditorState>(handle);
}
