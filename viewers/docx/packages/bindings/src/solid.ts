import type { Accessor } from 'solid-js';
import type { DocxCollaborationOptions } from 'docx-web-component';
import { contractOptions } from 'ooxml-ui/bindings';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { createEditorAssistant } from 'ooxml-ui/bindings/assistant/solid';
import { createEditorCollaboration } from 'ooxml-ui/bindings/collaboration/solid';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
import { createBindingState, createSolidBinding } from 'ooxml-ui/bindings/solid';
import type { EditorBinding, EditorHandle, EditorOptions, WordEditorState } from './index';
import { EDITOR_CONTRACT, mountEditorBinding } from './index';

export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/solid';
export { createAssistantBridgeState } from 'ooxml-ui/bindings/assistant/solid';

export interface WordEditorProps extends EditorOptions {
	class?: string;
	/** Receives the handle after mount. Its calls throw "not mounted" once the editor unmounts. */
	editorRef?: (handle: EditorHandle) => void;
}

/**
 * Solid lifecycle adapter over the shared editor binding. Below an `OfficeDefaultsProvider` the
 * theme, colours and locale it leaves out come from there.
 */
export const WordEditor = withOfficeDefaults(
	createSolidBinding<WordEditorProps, EditorHandle, EditorOptions, EditorBinding>({
		handle: EDITOR_CONTRACT.handle,
		mount: mountEditorBinding,
		options: (props) => contractOptions(EDITOR_CONTRACT, props),
		contract: EDITOR_CONTRACT,
	}),
);

/**
 * The editor's reactive state through the handle `editorRef` gave (an accessor, so a signal
 * holding it works): `null` until the handle arrives and after unmount.
 */
export function createWordEditorState(
	handle: Accessor<EditorHandle | undefined>,
): Accessor<WordEditorState | null> {
	return createBindingState<WordEditorState>(handle);
}

/**
 * Collaboration through the handle `editorRef` gave. `state()` is the status, `peers`, `owner` and
 * `error`, beside `join({ roomId })`, `leave()` and `reconnect()`. The `collaboration` prop wins over
 * `join`. A remounted editor joins its room again; disposing the caller does not leave it.
 */
export function createWordCollaboration(handle: Accessor<EditorHandle | undefined>) {
	return createEditorCollaboration<DocxCollaborationOptions>(handle);
}

/**
 * Bring your own assistant, through the handle `editorRef` gave: hand `describe()` to your model and
 * its tool calls to `call()`, and show `state().pending` for a person to `approve` or `reject`. The
 * document is unchanged until then. An approved edit loads the changed document, so the undo
 * history is lost; an editor in a live room refuses edits. `options` is an accessor, so it may read
 * signals. Disposing the caller rejects what is pending.
 */
export function createWordAssistant(
	handle: Accessor<EditorHandle | undefined>,
	options?: Accessor<EditorAssistantOptions>,
) {
	return createEditorAssistant('docx', handle, options);
}
