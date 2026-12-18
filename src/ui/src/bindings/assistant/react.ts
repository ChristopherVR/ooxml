// `ooxml-ui/bindings/assistant/react`.
import { useCallback, useMemo, useSyncExternalStore } from 'react';
import { useFollow, type ReactFollowTarget } from '../follow/react';
import {
	createEditorAssistant,
	type EditorAssistant,
	type EditorAssistantOptions,
} from './editor-assistant';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types';

/**
 * The assistant of the editor behind `ref`: the state (`pending`, `mode`...) with `describe`,
 * `call`, `approve` and `reject`, which keep their identity. Unmounting rejects what is pending.
 */
export function useEditorAssistant(
	format: AssistantFormat,
	ref: ReactFollowTarget,
	options: EditorAssistantOptions = {},
): AssistantState & AssistantCommands & { readonly bridge: AssistantBridge } {
	const { controller, state } = useFollow<AssistantState, EditorAssistant>(
		() => createEditorAssistant(format, options),
		ref,
		(assistant) => assistant.update(options),
	);
	const { bridge } = controller;
	return useMemo(() => {
		const { describe, call, approve, reject } = controller;
		return { ...state, describe, call, approve, reject, bridge };
	}, [controller, state, bridge]);
}

/** The state of a shared bridge, for a chat panel that holds no editor itself. */
export function useAssistantBridge(bridge: AssistantBridge): AssistantState {
	const subscribe = useCallback((onChange: () => void) => bridge.subscribe(onChange), [bridge]);
	return useSyncExternalStore(subscribe, bridge.getSnapshot, bridge.getSnapshot);
}
