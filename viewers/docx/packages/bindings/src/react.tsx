import type { RefObject } from 'react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
import {
	EDITOR_CONTRACT,
	mountEditorBinding,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type WordEditorState,
} from './index';
export interface WordEditorProps extends EditorOptions {
	className?: string;
}
/**
 * React owns the host and the lifecycle; `<docx-editor>` owns all editor behaviour. The ref is the
 * handle, and it carries the state `useWordEditorState` reads.
 */
export const WordEditor = createReactBinding<
	WordEditorProps,
	EditorHandle,
	EditorOptions,
	EditorBinding
>({
	displayName: 'WordEditor',
	handle: EDITOR_CONTRACT.handle,
	mount: mountEditorBinding,
	contract: EDITOR_CONTRACT,
});

/**
 * The editor's reactive state through the `WordEditor` ref: dirty, mode, view, zoom, page,
 * history, selection, collaboration. `null` before mount and after unmount; the same object
 * while nothing changed, so a component re-renders only on a real change.
 */
export function useWordEditorState(ref: RefObject<EditorHandle | null>): WordEditorState | null {
	return useBindingState<WordEditorState>(ref);
}
