import type { Accessor } from 'solid-js';
import { contractOptions } from 'ooxml-ui/bindings';
import { createBindingState, createSolidBinding } from 'ooxml-ui/bindings/solid';
import type { EditorBinding, EditorHandle, EditorOptions, WordEditorState } from './index';
import { EDITOR_CONTRACT, mountEditorBinding } from './index';

export interface WordEditorProps extends EditorOptions {
	class?: string;
	/** Receives the handle after mount. Its calls throw "not mounted" once the editor unmounts. */
	editorRef?: (handle: EditorHandle) => void;
}

/** Solid lifecycle adapter over the shared editor binding. */
export const WordEditor = createSolidBinding<
	WordEditorProps,
	EditorHandle,
	EditorOptions,
	EditorBinding
>({
	handle: EDITOR_CONTRACT.handle,
	mount: mountEditorBinding,
	options: (props) => contractOptions(EDITOR_CONTRACT, props),
	contract: EDITOR_CONTRACT,
});

/**
 * The editor's reactive state through the handle `editorRef` gave (an accessor, so a signal
 * holding it works): `null` until the handle arrives and after unmount.
 */
export function createWordEditorState(
	handle: Accessor<EditorHandle | undefined>,
): Accessor<WordEditorState | null> {
	return createBindingState<WordEditorState>(handle);
}
