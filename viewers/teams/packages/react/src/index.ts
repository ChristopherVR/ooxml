import {
	createElement,
	useEffect,
	useLayoutEffect,
	useMemo,
	useRef,
	useState,
	useSyncExternalStore,
	type ReactElement,
	type RefObject,
} from 'react';
import type {
	AssistantBridge,
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import { useEditorAssistant } from 'ooxml-ui/bindings/assistant/react';
import { teamsCollaboration, type TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import { withOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';
import { createReactBinding } from 'ooxml-ui/bindings/react';
import {
	TEAMS_CONTRACT,
	TEAMS_DEFAULT_RULES,
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	createTeams,
	mountTeamsElement,
	teamsStateStore,
	type MountedTeamsElement,
	type TeamsClient,
	type TeamsClientOptions,
	type TeamsElementProps,
	type TeamsHandle,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';
import {
	createTeamsBlocks,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from 'teams-viewer/blocks';

export type {
	TeamsClient,
	TeamsClientChangeDetail,
	TeamsClientOptions,
	TeamsErrorDetail,
	TeamsHandle,
	TeamsProps,
	TeamsState,
	TeamsStateSource,
	TeamsStatusDetail,
} from 'teams-viewer';
export type { TeamsBlockKind, TeamsBlockOptions, TeamsBlockSource } from 'teams-viewer/blocks';
export type { TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export { useAssistantBridge } from 'ooxml-ui/bindings/assistant/react';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
export { OfficeDefaultsProvider, useOfficeDefaults } from 'ooxml-ui/bindings/defaults/react';

export type TeamsComponentProps = TeamsElementProps;

/**
 * `<Teams workspaceId="acme" userName="Ada" config={...} onOpenFile={...} ref={teams} />`: the
 * full UI. The `ref` is a `TeamsHandle` (`client`, `getState`, `subscribe`, `selectChannel`,
 * `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`). `className` goes on the
 * `<teams-app>` element; it sits in a `display: contents` host `<div>`. An
 * `OfficeDefaultsProvider` above supplies `locale` and `theme` where the prop is left out; Teams has
 * no colour option, so it ignores the provider's `themeColors`.
 */
export const Teams = withOfficeDefaults(
	createReactBinding<TeamsComponentProps, TeamsHandle, TeamsElementProps, MountedTeamsElement>({
		displayName: 'Teams',
		// The contract's `state` puts the shared state store on the handle (`useTeamsState(ref)`).
		contract: TEAMS_CONTRACT,
		handle: TEAMS_HANDLE,
		handleOptions: TEAMS_HANDLE_OPTIONS,
		mount: (host, options) => mountTeamsElement(host, options),
		// The host <div> generates no box, so <teams-app> lays out as before; `className` goes to the
		// element, where every binding puts the host class.
		host: () => ({ style: { display: 'contents' } }),
	}),
	TEAMS_DEFAULT_RULES,
);

/**
 * The raw hook: a core client for `options`, recreated when the workspace, user or server change
 * and destroyed on unmount. Returns `null` until mounted (and while `options` is `null`).
 *
 *   const client = useTeamsClient({ workspaceId: 'acme', user, config });
 *   const state = useTeamsState(client);
 */
export function useTeamsClient(options: TeamsClientOptions | null): TeamsClient | null {
	const [client, setClient] = useState<TeamsClient | null>(null);
	const key = options ? JSON.stringify([options.workspaceId, options.user, options.config]) : '';
	const latest = useRef(options);
	latest.current = options;
	useEffect(() => {
		const opts = latest.current;
		if (!opts) return;
		const created = createTeams(opts);
		setClient(created);
		return () => {
			created.destroy();
			setClient(null);
		};
	}, [key]);
	return client;
}

/** A client, a handle, or the `ref` of a mounted `<Teams>`. */
export type TeamsStateInput = TeamsStateSource | RefObject<TeamsHandle | null> | null | undefined;

/**
 * What `input` holds now. A ref fills during commit, and a `<Teams>` that is mounted again hands
 * out a new handle, so the ref is read after every commit.
 */
function useHeld<S extends object>(input: S | RefObject<S | null> | null | undefined): S | null {
	const ref = input && 'current' in input ? input : null;
	const [held, setHeld] = useState<S | null>(null);
	useLayoutEffect(() => {
		const current = ref?.current ?? null;
		if (current !== held) setHeld(() => current);
	});
	return ref ? held : ((input as S | null | undefined) ?? null);
}

/**
 * The current immutable state; re-renders on every change (`useSyncExternalStore`). Pass a client
 * from `useTeamsClient`, or the `ref` of a mounted `<Teams>` to follow the UI on screen through
 * the binding's shared state store (it follows every client the element starts and a `<Teams>`
 * that is mounted again, and is `null` before mount and after unmount).
 */
export function useTeamsState(input: TeamsStateInput): TeamsState | null {
	const source = useHeld<TeamsStateSource>(input);
	// One store per source: a new store each render would resubscribe on every render.
	const store = useMemo(() => teamsStateStore(source), [source]);
	return useSyncExternalStore(store.subscribe, store.getSnapshot, () => null) ?? null;
}

/**
 * Who is here and the connection, for a status chip or people list outside the app: `status`,
 * `mode`, `people`, `peers` (everybody but this window), `role` and `readOnly`. Pass what
 * `useTeamsState` takes. It is read-only: a workspace is shared by nature, so there is no room to
 * join or leave (the handle has `connect` and `disconnect`). `status` is `off` while no client runs.
 *
 *   const { status, peers } = useTeamsCollaboration(teams);   // <Teams ref={teams} ... />
 */
export function useTeamsCollaboration(input: TeamsStateInput): TeamsCollaborationState {
	return teamsCollaboration(useTeamsState(input));
}

/**
 * Bring your own assistant: `describe()` gives your model the tools to list channels, read messages
 * and draft a message, `call()` runs what it asks for. A draft waits in `pending` until a person
 * calls `approve(id)`, in every `mode`: nothing is ever posted by itself. Pass the `ref` of a
 * mounted `<Teams>` or a client. Unmounting rejects what is pending. It makes no request of its own
 * and needs the policy feature `teamsContext` when you pass a `policy`.
 *
 *   const { pending, describe, call, approve, reject } = useTeamsAssistant(teams);
 */
export function useTeamsAssistant(
	input: TeamsBlocksInput,
	options?: EditorAssistantOptions,
): AssistantState & AssistantCommands & { readonly bridge: AssistantBridge } {
	return useEditorAssistant('teams', input, options);
}

/** The client behind a blocks source: a handle's live one, or the client itself. */
const clientOfSource = (source: TeamsBlockSource | null): TeamsClient | null =>
	!source ? null : 'element' in source ? source.client : source;

/** `useTeamsClient` and `useTeamsState` in one call: `const { client, state } = useTeams(options)`. */
export function useTeams(options: TeamsClientOptions | null): {
	client: TeamsClient | null;
	state: TeamsState | null;
} {
	const client = useTeamsClient(options);
	return { client, state: useTeamsState(client) };
}

/** What `useTeamsBuildingBlocks` follows: a client or the `ref` of a mounted `<Teams>`. */
export type TeamsBlocksInput = TeamsBlockSource | RefObject<TeamsHandle | null> | null | undefined;

/**
 * The standalone pieces of the app (channel list, messages, composer, pre-join, call controls,
 * call stage) over a client or a mounted `<Teams>`. Render each with `<TeamsBlock>` or put
 * `ref={blocks.ref('channels')}` on your own element.
 *
 *   const { client, state } = useTeams(options);
 *   const blocks = useTeamsBuildingBlocks(client, { locale: 'de' });
 *   <TeamsBlock blocks={blocks} kind="channels" />
 */
export function useTeamsBuildingBlocks(
	input: TeamsBlocksInput,
	options: TeamsBlockOptions = {},
): {
	blocks: TeamsBlocks;
	ref: TeamsBlocks['ref'];
	client: TeamsClient | null;
	state: TeamsState | null;
} {
	const [blocks] = useState(() => createTeamsBlocks(null, options));
	const source = useHeld<TeamsBlockSource>(input);
	useEffect(() => {
		blocks.setSource(source);
		// StrictMode and unmount: stop following; the hosts leave through their ref callbacks.
		return () => blocks.setSource(null);
	}, [blocks, source]);
	const { locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage } = options;
	useEffect(() => {
		blocks.update({ locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage });
	}, [blocks, locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage]);
	const state = useTeamsState(input);
	// The client is read like the state, from the store: a handle's client follows its restarts.
	const store = useMemo(() => teamsStateStore(source), [source]);
	const client = useSyncExternalStore(
		store.subscribe,
		() => clientOfSource(source),
		() => null,
	);
	return { blocks, ref: blocks.ref, client, state };
}

/** One building block in a `<div>`: `<TeamsBlock blocks={blocks} kind="composer" />`. */
export function TeamsBlock(props: {
	blocks: { ref: TeamsBlocks['ref'] };
	kind: TeamsBlockKind;
	className?: string | undefined;
}): ReactElement {
	return createElement('div', { ref: props.blocks.ref(props.kind), className: props.className });
}
