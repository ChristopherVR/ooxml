import type { RefObject } from 'react';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/react';
import { useEditorCollaboration } from 'ooxml-ui/bindings/collaboration/react';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
import { createReactBinding, useBindingState } from 'ooxml-ui/bindings/react';
import type { XlsxCollaborationOptions } from 'xlsx-web-component';
import {
	EDITOR_CONTRACT,
	mountEditor,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type SpreadsheetEditorState,
} from './index';

/**
 * Theme, colours and locale for every Office editor below, whatever its product; a prop on the
 * editor wins. `useOfficeDefaults` reads them.
 */
export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
/** The state of a bridge shared by several editors, for a chat panel that holds no editor. */
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/react';

export interface SpreadsheetEditorProps extends EditorOptions {
	className?: string;
}
/** React owns the host and the lifecycle; `<xlsx-editor>` owns all editor behaviour. */
export const SpreadsheetEditor = withOfficeDefaults(
	createReactBinding<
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
	}),
);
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

/**
 * Collaboration for the host's own Share button, status and people list: the state of the editor
 * behind `ref` (pass the ref itself) with `join`, `leave` and `reconnect`. `join` waits for the
 * editor, a remounted editor joins again, and unmounting the calling component does not leave the
 * room. The `collaboration` prop wins over `join`.
 */
export const useExcelCollaboration = (ref: RefObject<EditorHandle | null>) =>
	useEditorCollaboration<XlsxCollaborationOptions>(ref);

/**
 * Bring your own assistant for the editor behind `ref`: send `describe()` to your model, hand its
 * tool calls to `call()` and show `pending` for a person to `approve` or `reject`. Unmounting the
 * calling component rejects what is pending. An approved edit opens the changed workbook, so undo
 * history and selection are lost.
 */
export const useExcelAssistant = (
	ref: RefObject<EditorHandle | null>,
	options?: EditorAssistantOptions,
) => useEditorAssistant('xlsx', ref, options);
