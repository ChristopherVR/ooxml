// `ooxml-ui/bindings/assistant/vue`.
import {
	onScopeDispose,
	shallowRef,
	toValue,
	watch,
	type MaybeRefOrGetter,
	type ShallowRef,
} from 'vue';
import { useFollow } from '../follow/vue';
import {
	createEditorAssistant,
	readAssistantOptions,
	type EditorAssistantOptions,
} from './editor-assistant';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types';

/**
 * The assistant of the editor behind a template ref: a readonly `state` ref (`pending`, `mode`...)
 * with `describe`, `call`, `approve` and `reject`. Pass the options as a ref or getter to change
 * them live. The end of the calling scope rejects what is pending.
 */
export function useEditorAssistant(
	format: AssistantFormat,
	target: MaybeRefOrGetter<unknown>,
	options: MaybeRefOrGetter<EditorAssistantOptions> = {},
): AssistantCommands & {
	readonly state: Readonly<ShallowRef<AssistantState>>;
	readonly bridge: AssistantBridge;
} {
	const assistant = createEditorAssistant(format, toValue(options));
	watch(
		// A copy, so a reactive object's own changes are followed too.
		() => readAssistantOptions(toValue(options)),
		(next) => assistant.update(next),
		{ flush: 'post' },
	);
	const state = useFollow(assistant, target);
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
export function useAssistantBridge(bridge: AssistantBridge): Readonly<ShallowRef<AssistantState>> {
	const state = shallowRef(bridge.getSnapshot());
	onScopeDispose(bridge.subscribe(() => (state.value = bridge.getSnapshot())));
	return state;
}
