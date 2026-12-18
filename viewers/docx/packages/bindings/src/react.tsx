import type { RefObject } from 'react';
import type { DocxCollaborationOptions } from 'docx-web-component';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/react';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/react';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
import {
	EDITOR_CONTRACT,
	mountEditorBinding,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type WordEditorState,
} from './index';

export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/react';

export interface WordEditorProps extends EditorOptions {
	className?: string;
}
/**
 * React owns the host and the lifecycle; `<docx-editor>` owns all editor behaviour. The ref is the
 * handle, and it carries the state `useWordEditorState` reads. Below an `OfficeDefaultsProvider` the
 * theme, colours and locale it leaves out come from there.
 */
export const WordEditor = withOfficeDefaults(
	createReactBinding<WordEditorProps, EditorHandle, EditorOptions, EditorBinding>({
		displayName: 'WordEditor',
		handle: EDITOR_CONTRACT.handle,
		mount: mountEditorBinding,
		contract: EDITOR_CONTRACT,
	}),
);

/**
 * The editor's reactive state through the `WordEditor` ref: dirty, mode, view, zoom, page,
 * history, selection, collaboration. `null` before mount and after unmount; the same object
 * while nothing changed, so a component re-renders only on a real change.
 */
export function useWordEditorState(ref: RefObject<EditorHandle | null>): WordEditorState | null {
	return useBindingState<WordEditorState>(ref);
}

/**
 * Collaboration through the `WordEditor` ref (pass the ref, not `ref.current`): `status`, `peers`,
 * `owner`, `error` and the rest of the state, with `join({ roomId })`, `leave()` and `reconnect()`,
 * which keep their identity. The `collaboration` prop wins over `join`. A remounted editor joins its
 * room again; unmounting the component that calls the hook does not leave it.
 */
export function useWordCollaboration(ref: RefObject<EditorHandle | null>) {
	return useEditorCollaboration<DocxCollaborationOptions>(ref);
}

/**
 * Bring your own assistant, through the `WordEditor` ref: hand `describe()` to your model and its
 * tool calls to `call()`, and show `pending` for a person to `approve` or `reject`. The document is
 * unchanged until then. An approved edit loads the changed document, so the undo history is lost;
 * an editor in a live room refuses edits. Unmounting the calling component rejects what is pending.
 */
export function useWordAssistant(
	ref: RefObject<EditorHandle | null>,
	options?: EditorAssistantOptions,
) {
	return useEditorAssistant('docx', ref, options);
}
