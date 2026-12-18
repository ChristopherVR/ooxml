import { attachState, type StateStore } from 'ooxml-ui/bindings';
import {
	createEditorAssistant,
	type EditorAssistant,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import { teamsCollaboration, type TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import { createElementState } from 'ooxml-ui/bindings/element-state';
import {
	TEAMS_STATE,
	mountTeamsElement,
	teamsStateSource,
	teamsStateStore,
	type MountedTeamsElement,
	type TeamsApp as TeamsAppElement,
	type TeamsElementProps,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';

// The raw store, the element itself and the building blocks, for your own UI or plain
// `<teams-app>` markup: the private `teams-viewer` package is inlined into this one when it is
// built, so re-export what users need.
export {
	TeamsApp,
	createTeams,
	defineTeamsApp,
	teamsStateSource,
	type TeamsClient,
	type TeamsClientChangeDetail,
	type TeamsClientOptions,
	type TeamsElementProps,
	type TeamsErrorDetail,
	type TeamsHandle,
	type TeamsProps,
	type TeamsState,
	type TeamsStateSource,
	type TeamsStatusDetail,
} from 'teams-viewer';
export {
	TEAMS_BLOCKS,
	createTeamsBlocks,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from 'teams-viewer/blocks';
export type { TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistant,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
/** Theme and locale shared by several mounts: spread one object into each (colours are ignored). */
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';

/**
 * What `mountTeams` returns: the `TeamsHandle` (`element`, `client`, `getState`, `subscribe`,
 * `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, ...) plus `update` and
 * `destroy`.
 */
export interface MountedTeams extends MountedTeamsElement {
	/**
	 * The shared state store (`subscribe`, `getSnapshot`), the one every framework's state hook
	 * reads: the workspace on screen, `null` while no client runs and after `destroy()`.
	 */
	readonly state: StateStore<TeamsState | null>;
}

/** Create a `<teams-app>` inside `container` and keep it in sync with `props`. */
export function mountTeams(container: HTMLElement, props: TeamsElementProps = {}): MountedTeams {
	const mounted = mountTeamsElement(container, props);
	const state = createElementState(mounted.element, TEAMS_STATE);
	const destroy = mounted.destroy;
	return attachState(
		Object.assign(mounted, {
			state: state.store,
			destroy() {
				state.dispose();
				destroy();
			},
		}),
		state.store,
	);
}

/** What `createTeamsCollaboration` returns. */
export interface TeamsCollaboration {
	/** Calls `onChange` after every change; returns the unsubscribe. */
	subscribe(onChange: () => void): () => void;
	/** The same object until something changed. */
	getSnapshot(): TeamsCollaborationState;
}

/**
 * Who is here and the connection, for a status chip or people list outside the app: `status`,
 * `mode`, `people`, `peers` (everybody but this window), `role` and `readOnly`. Pass what `mountTeams`
 * returned, a `<teams-app>` element or a client. It is read-only: a workspace is shared by nature,
 * so there is no room to join or leave (use `connect` and `disconnect`). `status` is `off` while no
 * client runs.
 *
 *   const presence = createTeamsCollaboration(mounted);
 *   const stop = presence.subscribe(() => render(presence.getSnapshot()));
 */
export function createTeamsCollaboration(
	source: TeamsStateSource | TeamsAppElement,
): TeamsCollaboration {
	const store = teamsStateStore(teamsStateSource(source));
	return {
		subscribe: (onChange) => store.subscribe(onChange),
		getSnapshot: () => teamsCollaboration(store.getSnapshot()),
	};
}

/**
 * Bring your own assistant: `describe()` gives your model the tools to list channels, read messages
 * and draft a message, `call()` runs what it asks for. A draft waits in `getSnapshot().pending` until
 * a person calls `approve(id)`, in every `mode`: nothing is ever posted by itself. Point it with
 * `follow` at what `mountTeams` returned, a `<teams-app>` element or a client, and call `release()`
 * before you remove the workspace: that rejects what is pending. It makes no request of its own and
 * needs the policy feature `teamsContext` when you pass a `policy`.
 *
 *   const assistant = createTeamsAssistant();
 *   assistant.follow(mounted);
 *   assistant.subscribe(() => render(assistant.getSnapshot().pending));
 */
export const createTeamsAssistant = (options?: EditorAssistantOptions): EditorAssistant =>
	createEditorAssistant('teams', options);
