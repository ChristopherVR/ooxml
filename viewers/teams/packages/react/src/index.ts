import {
	createElement,
	useCallback,
	useEffect,
	useRef,
	useState,
	useSyncExternalStore,
	type ReactElement,
	type RefObject,
} from 'react';
import { createReactBinding } from 'ooxml-ui/bindings/react';
import {
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	createTeams,
	createTeamsBlocks,
	mountTeamsElement,
	type MountedTeamsElement,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
	type TeamsClient,
	type TeamsClientOptions,
	type TeamsElementProps,
	type TeamsHandle,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';

export type {
	TeamsBlockKind,
	TeamsBlockOptions,
	TeamsBlockSource,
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

export type TeamsComponentProps = TeamsElementProps;

/**
 * `<Teams workspaceId="acme" userName="Ada" config={...} onOpenFile={...} ref={teams} />`: the
 * full UI. The `ref` is a `TeamsHandle` (`client`, `getState`, `subscribe`, `selectChannel`,
 * `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`). `className` goes on the
 * `<teams-app>` element; it sits in a `display: contents` host `<div>`.
 */
export const Teams = createReactBinding<
	TeamsComponentProps,
	TeamsHandle,
	TeamsElementProps,
	MountedTeamsElement
>({
	displayName: 'Teams',
	handle: TEAMS_HANDLE,
	handleOptions: TEAMS_HANDLE_OPTIONS,
	mount: (host, options) => mountTeamsElement(host, options),
	// The host <div> generates no box, so <teams-app> lays out as before; `className` goes to the
	// element, where every binding puts the host class.
	host: () => ({ style: { display: 'contents' } }),
});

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

const NO_UNSUBSCRIBE = (): void => {};
const resolve = (input: TeamsStateInput): TeamsStateSource | null =>
	!input ? null : 'current' in input ? input.current : input;

/**
 * The current immutable state; re-renders on every change (`useSyncExternalStore`). Pass a client
 * from `useTeamsClient`, or the `ref` of a mounted `<Teams>` to follow the UI on screen (call it in
 * the component that renders `<Teams ref={ref}>`; it follows every client the element starts).
 */
export function useTeamsState(input: TeamsStateInput): TeamsState | null {
	const subscribe = useCallback(
		(listener: () => void) => {
			try {
				return resolve(input)?.subscribe(listener) ?? NO_UNSUBSCRIBE;
			} catch {
				return NO_UNSUBSCRIBE;
			}
		},
		[input],
	);
	return useSyncExternalStore(
		subscribe,
		() => resolve(input)?.getState() ?? null,
		() => null,
	);
}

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
	const source = !input ? null : 'current' in input ? input.current : input;
	useEffect(() => {
		blocks.setSource(!input ? null : 'current' in input ? input.current : input);
		// StrictMode and unmount: stop following; the hosts leave through their ref callbacks.
		return () => blocks.setSource(null);
	}, [blocks, input, source]);
	const { locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage } = options;
	useEffect(() => {
		blocks.update({ locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage });
	}, [blocks, locale, onOpenFile, onCreateChannel, onCallPanel, onDeleteMessage]);
	const state = useTeamsState(input);
	const client = !source ? null : 'element' in source ? source.client : source;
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
