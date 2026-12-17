import type { RefObject } from 'react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
import {
	EDITOR_CONTRACT,
	mountEditor,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type SpreadsheetEditorState,
} from './index';
export interface SpreadsheetEditorProps extends EditorOptions {
	className?: string;
}
/** React owns the host and the lifecycle; `<xlsx-editor>` owns all editor behaviour. */
export const SpreadsheetEditor = createReactBinding<
	SpreadsheetEditorProps,
	EditorHandle,
	EditorOptions,
	EditorBinding,
	EditorHandle['element'],
	SpreadsheetEditorState
>({
	displayName: 'SpreadsheetEditor',
	handle: EDITOR_CONTRACT.handle,
	mount: mountEditor,
	contract: EDITOR_CONTRACT,
});
/**
 * The editor's state through the component's ref (`dirty`, `mode`, `zoom`, `activeSheet`,
 * `selection`, `canUndo`, ...), re-rendering when it changes; `null` before mount and after
 * unmount.
 */
export function useSpreadsheetEditorState(
	ref: RefObject<EditorHandle | null>,
): SpreadsheetEditorState | null {
	return useBindingState<SpreadsheetEditorState>(ref);
}
