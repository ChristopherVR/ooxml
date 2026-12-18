// `ooxml-ui/bindings/assistant`: bring your own assistant, framework-neutral. The hooks are the
// `/react`, `/vue` and `/solid` subpaths; Angular products use `injectEditorAssistant`, Svelte and
// plain JavaScript the controller (a store: `readableState(assistant)`).
import { injectFollow, type AngularFollow } from '../follow/angular';
import {
	createEditorAssistant,
	readAssistantOptions,
	type EditorAssistantOptions,
} from './editor-assistant';
import type { AssistantBridge, AssistantCommands, AssistantFormat, AssistantState } from './types';

export { createAssistantBridge } from './bridge';
export {
	createEditorAssistant,
	readAssistantOptions,
	type EditorAssistant,
	type EditorAssistantOptions,
} from './editor-assistant';
export type * from './types';
export type { AiPolicy, AiWriteMode } from 'ooxml-core/ai';
export type { FollowController } from '../follow/index';
export type { AngularFollow } from '../follow/angular';

/**
 * Angular: the assistant of the editor a `viewChild` signal holds, as a `state` signal with the
 * commands. `options` is read in an effect, so it may read signals. Pass Angular's own functions
 * (`{ signal, effect, untracked, inject, DestroyRef }`) and call it in an injection context.
 */
export function injectEditorAssistant(
	angular: AngularFollow,
	format: AssistantFormat,
	target: () => unknown,
	options: () => EditorAssistantOptions = () => ({}),
): AssistantCommands & { readonly state: () => AssistantState; readonly bridge: AssistantBridge } {
	const assistant = createEditorAssistant(format, angular.untracked(options));
	angular.effect(() => {
		const next = readAssistantOptions(options());
		angular.untracked(() => assistant.update(next));
	});
	const state = injectFollow(angular, assistant, target);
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
