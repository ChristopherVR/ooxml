// Presence, the assistant and the shared defaults for Svelte components. A plain module, not a runes
// file: `toStore` follows a getter over `$state` and `fromStore` makes the result reactive, so the
// one bundled runtime serves them without another entry for the host's Svelte compiler.
import { getContext, onDestroy, setContext, untrack } from 'svelte';
import { fromStore, readable, toStore } from 'svelte/store';
import {
	createEditorAssistant,
	readAssistantOptions,
	type AssistantBridge,
	type AssistantCommands,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import { teamsCollaboration, type TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import { svelteDefaults, type SvelteDefaults } from 'ooxml-ui/bindings/defaults';
import { teamsStateStore, type TeamsStateSource } from 'teams-viewer';
import type { TeamsBlockSource } from 'teams-viewer/blocks';
import { followUntracked } from './store';

const defaults = svelteDefaults({ getContext, setContext });

/**
 * Theme and locale for every Office component below the calling one, whatever its product. Call it
 * while a component initialises, with a getter to follow `$state`: `setOfficeDefaults(() => ({ theme,
 * locale }))`. A prop on a component wins. Teams ignores `themeColors`: it has no colour option.
 */
export const setOfficeDefaults: SvelteDefaults['setOfficeDefaults'] = defaults.setOfficeDefaults;
/** The defaults in effect here, as a getter; an empty object without `setOfficeDefaults` above. */
export const getOfficeDefaults: SvelteDefaults['getOfficeDefaults'] = defaults.getOfficeDefaults;

/**
 * Who is here and the connection, for a status chip or people list outside the app: `status`,
 * `mode`, `people`, `peers` (everybody but this window), `role` and `readOnly`. Pass a getter for the
 * `handle` of a mounted `Teams` or a client; read `state` in markup, `$derived` or an effect. It is
 * read-only: a workspace is shared by nature, so there is no room to join or leave (the handle has
 * `connect` and `disconnect`). `status` is `off` while no client runs.
 *
 *   let handle = $state();   // <Teams bind:handle ... />
 *   const presence = useTeamsCollaboration(() => handle);   // {presence.state.status}
 */
export function useTeamsCollaboration(source: () => TeamsStateSource | null | undefined): {
	readonly state: TeamsCollaborationState;
} {
	// A fresh object each time: `toStore` hands a new subscriber its first value and skips the current
	// one when the two are equal, so a source that went away and came back would read as gone.
	const sources = toStore(() => ({ current: source() }));
	const presence = fromStore(
		readable(teamsCollaboration(null), (set) => {
			let stop = (): void => {};
			const end = sources.subscribe(({ current }) => {
				stop();
				stop = followUntracked(teamsStateStore(current), (state) => set(teamsCollaboration(state)));
			});
			return () => {
				end();
				stop();
			};
		}),
	);
	return {
		get state() {
			return presence.current;
		},
	};
}

/**
 * Bring your own assistant: `describe()` gives your model the tools to list channels, read messages
 * and draft a message, `call()` runs what it asks for. A draft waits in `state.pending` until a
 * person calls `approve(id)`, in every `mode`: nothing is ever posted by itself. Call it while a
 * component initialises, with getters for the `handle` of a mounted `Teams` (or a client) and for
 * the options. The end of the component rejects what is pending. It makes no request of its own and
 * needs the policy feature `teamsContext` when you pass a `policy`.
 *
 *   const assistant = useTeamsAssistant(() => handle);   // {#each assistant.state.pending as draft}
 */
export function useTeamsAssistant(
	source: () => TeamsBlockSource | null | undefined,
	options: () => EditorAssistantOptions = () => ({}),
): AssistantCommands & { readonly state: AssistantState; readonly bridge: AssistantBridge } {
	const assistant = createEditorAssistant('teams', untrack(options));
	const view = fromStore(
		readable(assistant.getSnapshot(), (set) => followUntracked(assistant, (state) => set(state!))),
	);
	const stops = [
		toStore(() => readAssistantOptions(options())).subscribe((next) =>
			untrack(() => assistant.update(next)),
		),
		toStore(source).subscribe((target) => untrack(() => assistant.follow(target))),
	];
	onDestroy(() => {
		for (const stop of stops) stop();
		assistant.release();
	});
	const { describe, call, approve, reject } = assistant;
	return {
		get state() {
			return view.current;
		},
		describe,
		call,
		approve,
		reject,
		get bridge() {
			return assistant.bridge;
		},
	};
}
