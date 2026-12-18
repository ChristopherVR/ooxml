// Presence, the assistant and the shared defaults for Angular: the kit's framework-neutral halves
// with this package's own copy of Angular's functions passed in.
import {
	DestroyRef,
	InjectionToken,
	computed,
	effect,
	inject,
	signal,
	untracked,
	type Signal,
} from '@angular/core';
import {
	injectEditorAssistant,
	type AssistantBridge,
	type AssistantCommands,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import { teamsCollaboration, type TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import { angularDefaults, type AngularDefaults } from 'ooxml-ui/bindings/defaults';
import type { TeamsState } from 'teams-viewer';
import type { TeamsBlockSource } from 'teams-viewer/blocks';

export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export type { TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';

const defaults = angularDefaults({ InjectionToken, inject, computed });

/**
 * Theme and locale for every Office component below, whatever its product, for
 * `bootstrapApplication`, a route or a component's `providers`. Pass a function that reads signals
 * to change them live: `provideOfficeDefaults(() => ({ theme: theme() }))`. An input on a component
 * wins. Teams ignores `themeColors`: it has no colour option.
 */
export const provideOfficeDefaults: AngularDefaults['provideOfficeDefaults'] =
	defaults.provideOfficeDefaults;
/** The defaults in effect here as a signal; needs an injection context. */
export const injectOfficeDefaults: AngularDefaults['injectOfficeDefaults'] =
	defaults.injectOfficeDefaults;

/**
 * Who is here and the connection as a signal, for a status chip or people list outside the app:
 * `status`, `mode`, `people`, `peers` (everybody but this window), `role` and `readOnly`. Pass the
 * `viewChild` of a `<teams-workspace>` or a function that returns a `TeamsService`. It is read-only:
 * a workspace is shared by nature, so there is no room to join or leave (use `connect` and
 * `disconnect`). `status` is `off` while no client runs.
 *
 *   readonly workspace = viewChild(TeamsWorkspaceComponent);
 *   readonly presence = injectTeamsCollaboration(this.workspace);   // presence().status
 */
export function injectTeamsCollaboration(
	source: () => { readonly state: () => TeamsState | null } | null | undefined,
): Signal<TeamsCollaborationState> {
	return computed(() => teamsCollaboration(source()?.state()));
}

/**
 * Bring your own assistant: `describe()` gives your model the tools to list channels, read messages
 * and draft a message, `call()` runs what it asks for. A draft waits in `state().pending` until a
 * person calls `approve(id)`, in every `mode`: nothing is ever posted by itself. Pass the
 * `viewChild` of a `<teams-workspace>` or a signal of a client (`TeamsService.client`); `options` may
 * read signals. Call it in an injection context; destroying the component rejects what is pending.
 * It makes no request of its own and needs the policy feature `teamsContext` when you pass a `policy`.
 *
 *   readonly assistant = injectTeamsAssistant(this.workspace);
 */
export function injectTeamsAssistant(
	source: () => TeamsBlockSource | null | undefined,
	options?: () => EditorAssistantOptions,
): AssistantCommands & {
	readonly state: Signal<AssistantState>;
	readonly bridge: AssistantBridge;
} {
	const bound = injectEditorAssistant(
		{ signal, effect, untracked, inject, DestroyRef },
		'teams',
		source,
		options,
	);
	// Not a copy: `bridge` is a getter that follows the options.
	return bound as typeof bound & { readonly state: Signal<AssistantState> };
}
