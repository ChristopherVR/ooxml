// The imperative handle every Teams binding exposes and the reactive state it carries: the handle
// members and how they behave before mount, the element's state for the shared binding kit, and
// the store every state hook reads. The props, events and wiring are in `bind.ts`.
import type { TeamsClient, TeamsState } from 'ooxml-core/teams';
import { stateOf, type HandleSpec, type StateSpec, type StateStore } from '../../bindings/index';
import type { OpenFileDetail, TeamsApp } from './teams-app';

/**
 * Anything that holds Teams state: a core `TeamsClient`, the handle of a mounted binding or the
 * `<teams-app>` element (through `teamsStateSource`). The state hooks of every binding read one.
 */
export interface TeamsStateSource {
	getState(): TeamsState | null;
	/** Calls `listener` after every change; returns the unsubscribe. */
	subscribe(listener: () => void): () => void;
}

/**
 * The imperative handle of every Teams binding (React `ref`, Vue template ref, Angular component,
 * Solid `ref` callback, Svelte `bind:this`, `mountTeams`). It is a `TeamsStateSource` for the
 * mounted element, so the state hooks follow the UI on screen, across client restarts.
 */
export interface TeamsHandle extends TeamsStateSource {
	/** The `<teams-app>` element. */
	readonly element: TeamsApp;
	/** The live core client, or `null` before mount, while signed out or disconnected. */
	readonly client: TeamsClient | null;
	/** Starts the client again (after `disconnect()`, or to reconnect now). */
	connect(): void;
	/** Stops the client until `connect()`. Nothing before mount. */
	disconnect(): void;
	/** Opens a channel or chat as if it was clicked; `false` when an unsaved preview kept it. */
	selectChannel(channelId: string): boolean;
	/** Posts a message to the selected channel or chat (the composer's draft is not touched). */
	send(input: Parameters<TeamsClient['send']>[0]): Promise<void>;
	/** Opens the call of a channel or chat (default the selected one) at its pre-join screen. */
	startCall(channelId?: string): void;
	/** Leaves the call. Nothing before mount. */
	leaveCall(): void;
	/** Shows a website or file in the content preview without posting it. */
	previewContent(detail: OpenFileDetail): void;
	/** Moves the keyboard to the message box (or the app bar). Nothing before mount. */
	focus(): void;
}

const NOT_MOUNTED = 'Teams is not mounted';

/** The handle members and how each behaves before mount (see `deferredHandle`). */
export const TEAMS_HANDLE: HandleSpec<TeamsHandle> = {
	element: 'get',
	client: { fallback: null },
	getState: 'optional-call',
	subscribe: 'call',
	connect: 'call',
	disconnect: 'optional-call',
	selectChannel: 'call',
	send: 'async',
	startCall: 'call',
	leaveCall: 'optional-call',
	previewContent: 'call',
	focus: 'optional-call',
};

/** The `DeferredHandleOptions` of every Teams binding. */
export const TEAMS_HANDLE_OPTIONS = { message: NOT_MOUNTED } as const;

/** The handle members for one element: what a binding exposes once it has mounted. */
export function teamsHandle(el: TeamsApp): TeamsHandle {
	return {
		element: el,
		get client() {
			return el.client;
		},
		getState: () => el.getState(),
		subscribe: (listener) => el.subscribeState(listener),
		connect: () => el.connect(),
		disconnect: () => el.disconnect(),
		selectChannel: (id) => el.openChannel(id),
		send: async (input) => {
			const client = el.client;
			if (!client) throw new Error('Teams is not connected');
			await client.send(input);
		},
		startCall: (channelId) => el.startCall(channelId),
		leaveCall: () => el.client?.leaveCall(),
		previewContent: (detail) => el.previewContent(detail),
		focus: () => void el.focusWorkspace(),
	};
}

/**
 * The element's state for the shared binding kit: the snapshot `<teams-app>` shows, following
 * every client it starts (`subscribeState`). Snapshots are immutable, so identity is equality.
 */
export const TEAMS_STATE: StateSpec<TeamsApp, TeamsState | null> = {
	read: (el) => el.getState(),
	subscribe: (el, onChange) => el.subscribeState(onChange),
	same: Object.is,
};

/**
 * The state store behind every Teams state hook: the shared store a binding's handle carries
 * (`stateOf`), or, for a client or another source, its own `subscribe` and `getState`.
 */
export function teamsStateStore(
	source: TeamsStateSource | null | undefined,
): StateStore<TeamsState | null> {
	if (!source) return { subscribe: () => () => undefined, getSnapshot: () => null };
	const shared = stateOf<TeamsState | null>(source);
	if (shared) return shared;
	return {
		subscribe: (listener) => source.subscribe(listener),
		getSnapshot: () => source.getState() ?? null,
	};
}

/** The state of a client, a handle or a `<teams-app>` element, as one source. */
export function teamsStateSource(source: TeamsStateSource | TeamsApp): TeamsStateSource {
	if ('subscribeState' in source)
		return { getState: () => source.getState(), subscribe: (l) => source.subscribeState(l) };
	return source;
}
