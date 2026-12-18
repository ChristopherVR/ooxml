// `ooxml-ui/bindings/assistant/solid`.
import { createEffect, createSignal, onCleanup, untrack, type Accessor } from 'solid-js';
import { createFollow } from '../follow/solid';
import {
	createEditorAssistant as createController,
	readAssistantOptions,
	type EditorAssistantOptions,
} from './editor-assistant';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types';

/**
 * The assistant of the editor whose handle `target()` holds: a `state` accessor (`pending`,
 * `mode`...) with `describe`, `call`, `approve` and `reject`. `options` is an accessor, so it may
 * read signals. Disposing the calling component rejects what is pending.
 */
export function createEditorAssistant(
	format: AssistantFormat,
	target: Accessor<unknown>,
	options: Accessor<EditorAssistantOptions> = () => ({}),
): AssistantCommands & {
	readonly state: Accessor<AssistantState>;
	readonly bridge: AssistantBridge;
} {
	const assistant = createController(format, untrack(options));
	createEffect(() => {
		const next = readAssistantOptions(options());
		untrack(() => assistant.update(next));
	});
	const state = createFollow(assistant, target);
	const { describe, call, approve, reject } = assistant;
	return {
		state,
		describe,
		call,
		approve,
		reject,
		get bridge() {
			return assistant.bridge;
		},
	};
}

/** The state of a shared bridge, for a chat panel that holds no editor itself. */
export function createAssistantBridgeState(bridge: AssistantBridge): Accessor<AssistantState> {
	const [state, setState] = createSignal(bridge.getSnapshot());
	onCleanup(bridge.subscribe(() => setState(() => bridge.getSnapshot())));
	return state;
}
