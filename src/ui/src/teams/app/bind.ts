// The contract every framework binding implements: the same props in, the same events out. The
// element bindings are lifecycle adapters only (create the element, forward props, re-emit events);
// behaviour lives in <teams-app>. Each binding also ships raw hooks over the core client, for apps
// that want to render their own UI (see `store.ts`). The wiring is the shared `ooxml-ui/bindings`
// kit; `bindTeams` adds the host class on top of it.
import type { TeamsClient, TeamsServerConfig, TeamsState } from 'ooxml-core/teams';
import {
	bindElement,
	eventArgs,
	listenEvents,
	pickProps,
	stateOf,
	syncClassName,
	type BindingContract,
	type StateSpec,
	type StateStore,
	type HandleSpec,
	type MountedBinding,
	type PropRule,
} from '../../bindings/index';
import {
	defineTeamsApp,
	type FileOpeners,
	type FileUploader,
	type OpenFileDetail,
	type TeamsApp,
} from './teams-app';
import type { FileEmbeds } from './content-preview';
import type { TeamsClientChangeDetail, TeamsErrorDetail, TeamsStatusDetail } from './lifecycle';

/** Session events of servers that require accounts. */
export interface TeamsSessionDetail {
	userId: string;
	expiresAt?: number;
}

export interface TeamsProps {
	/** Shared-state room: 1-128 alphanumeric, `-` or `_`. Default `demo`. */
	workspaceId?: string;
	userName?: string;
	/** Stable id for authorship. Defaults to one remembered in this browser. */
	userId?: string;
	/** Display language: a BCP 47 tag such as `de` or `zh-CN`. English, German, Spanish, French and Simplified Chinese ship; empty or unknown means English. */
	locale?: string;
	/** Server settings. Omit to use the settings dialog or local mode. */
	config?: TeamsServerConfig | null;
	uploadFile?: FileUploader;
	openers?: FileOpeners;
	embeds?: FileEmbeds;
	onReady?: (detail: { user: { id: string; name: string } }) => void;
	/** Cancel the event (`preventDefault`) to take over opening a file. */
	onOpenFile?: (detail: OpenFileDetail, event: CustomEvent<OpenFileDetail>) => void;
	onConfigChange?: (detail: { config: TeamsServerConfig }) => void;
	/** A client started (workspace, user or server changed) or stopped: `{ client }`. */
	onClientChange?: (detail: TeamsClientChangeDetail) => void;
	/** The connection status changed: `{ status, mode }`. */
	onStatusChange?: (detail: TeamsStatusDetail) => void;
	/** A client could not start, or its connection failed: `{ kind, error }`. */
	onError?: (detail: TeamsErrorDetail) => void;
	/** Someone signed in on a server that requires accounts. */
	onSignedIn?: (detail: TeamsSessionDetail) => void;
	/** The person signed out. */
	onSignedOut?: (detail: TeamsSessionDetail) => void;
	/** The server ended the session (expired or revoked); the sign-in screen is back. */
	onSessionEnded?: (detail: TeamsSessionDetail) => void;
}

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

type TeamsEventName =
	| 'teams-ready'
	| 'teams-open-file'
	| 'teams-config-change'
	| 'teams-client-change'
	| 'teams-status-change'
	| 'teams-error'
	| 'teams-signed-in'
	| 'teams-signed-out'
	| 'teams-session-ended';
type TeamsOption =
	| 'onReady'
	| 'onOpenFile'
	| 'onConfigChange'
	| 'onClientChange'
	| 'onStatusChange'
	| 'onError'
	| 'onSignedIn'
	| 'onSignedOut'
	| 'onSessionEnded';

type TeamsPropKey =
	| 'workspaceId'
	| 'userName'
	| 'userId'
	| 'locale'
	| 'config'
	| 'uploadFile'
	| 'openers'
	| 'embeds';

/** The props, events and handle of every Teams binding. */
export const TEAMS_CONTRACT: BindingContract<
	TeamsApp,
	Pick<TeamsProps, TeamsPropKey>,
	TeamsHandle,
	TeamsEventName,
	TeamsOption,
	TeamsState | null
> = {
	props: {
		workspaceId: { forward: 'changed', fallback: 'demo' },
		userName: { forward: 'changed', fallback: '' },
		userId: { forward: 'changed', fallback: '' },
		locale: { forward: 'changed', fallback: '' },
		// `null` clears the server settings; an omitted config keeps the dialog's or local mode.
		config: { forward: 'defined' },
		uploadFile: { forward: 'changed' },
		openers: { forward: 'changed', apply: (el, value) => (el.openers = value ?? {}) },
		embeds: { forward: 'changed', apply: (el, value) => (el.embeds = value ?? {}) },
	},
	events: {
		'teams-ready': { option: 'onReady' },
		'teams-open-file': { option: 'onOpenFile', args: eventArgs.detailAndEvent },
		'teams-config-change': { option: 'onConfigChange' },
		'teams-client-change': { option: 'onClientChange' },
		'teams-status-change': { option: 'onStatusChange' },
		'teams-error': { option: 'onError' },
		'teams-signed-in': { option: 'onSignedIn' },
		'teams-signed-out': { option: 'onSignedOut' },
		'teams-session-ended': { option: 'onSessionEnded' },
	},
	handle: TEAMS_HANDLE,
	state: TEAMS_STATE,
	// The standard callbacks are Teams events already (`teams-ready`, `teams-error`), so the kit
	// delivers each once, through the event, never a second time through the slot.
	lifecycle: { onReady: 'teams-ready', onError: 'teams-error' },
};

/** Push props onto the element. Only changed values are written, so frameworks can call it freely. */
export function applyTeamsProps(el: TeamsApp, props: TeamsProps, prev: TeamsProps = {}): void {
	const next = props as Record<string, unknown>;
	const before = prev as Record<string, unknown>;
	for (const [key, rule] of Object.entries(TEAMS_CONTRACT.props) as [
		string,
		PropRule<TeamsApp>,
	][]) {
		const value = next[key];
		if (value === before[key] || (rule.forward === 'defined' && value === undefined)) continue;
		const written = value === undefined && rule.fallback !== undefined ? rule.fallback : value;
		if (rule.apply) rule.apply(el, written);
		else (el as unknown as Record<string, unknown>)[key] = written;
	}
}

/** Subscribe to the element's events; the latest handlers are read through `get`. */
export function listenTeamsEvents(el: TeamsApp, get: () => TeamsProps): () => void {
	const unlisten = listenEvents(el, TEAMS_CONTRACT.events, get);
	return () => unlisten();
}

/** The props of `<teams-app>` plus the class list of its host element. */
export type TeamsElementProps = TeamsProps & { className?: string | undefined };

/**
 * Copies the defined, shared props out of a framework's props/instance object. `undefined` means
 * "not provided"; `config` keeps an explicit `null`. Handlers are not copied: events go through
 * the `get` callback of `bindTeams`.
 */
export function pickTeamsProps(
	source: { [K in TeamsPropKey]?: TeamsProps[K] | undefined } & { className?: string | undefined },
): TeamsElementProps {
	const picked = pickProps<TeamsElementProps>(TEAMS_CONTRACT, source, true);
	if (source.className) picked.className = source.className;
	return picked;
}

export interface TeamsBinding {
	/** Apply props; only values that changed since the last call are written. */
	update(next: TeamsElementProps): void;
	/** Stop listening for events. The element is left to the framework that owns it. */
	destroy(): void;
}

/**
 * Wires `el` to a framework's props: `update` pushes changed props (and the host class), and the
 * element's events call the handlers returned by `get` at event time.
 */
export function bindTeams(el: TeamsApp, get: () => TeamsElementProps): TeamsBinding {
	let className: string | undefined;
	const bound = bindElement(el, TEAMS_CONTRACT, get);
	return {
		update(next) {
			bound.update(next);
			syncClassName(el, className, next.className);
			className = next.className;
		},
		destroy: () => bound.unlisten(),
	};
}

/** What `mountTeamsElement` returns: the binding (`update`, `destroy`) and the handle members. */
export interface MountedTeamsElement extends MountedBinding<TeamsElementProps>, TeamsHandle {}

/**
 * Creates `<teams-app>` inside `host`, binds it to `options` and returns the binding with the
 * handle. The React, Vue and Solid components are generated from it with the shared
 * `ooxml-ui/bindings` factories; `mountTeams` in the vanilla package is the same function.
 */
export function mountTeamsElement(
	host: HTMLElement,
	options: TeamsElementProps = {},
): MountedTeamsElement {
	defineTeamsApp();
	const el = host.ownerDocument.createElement('teams-app') as TeamsApp;
	el.style.display = 'block';
	el.style.height = '100%';
	let current = options;
	const binding = bindTeams(el, () => current);
	binding.update(pickTeamsProps(current));
	host.append(el);
	const handle = teamsHandle(el);
	return Object.defineProperties(
		{
			update(next: TeamsElementProps) {
				current = next;
				binding.update(pickTeamsProps(next));
			},
			destroy() {
				binding.destroy();
				el.remove();
			},
		},
		Object.getOwnPropertyDescriptors(handle),
	) as MountedTeamsElement;
}
