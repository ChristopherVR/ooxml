import { createEffect, createSignal, onCleanup, type Accessor } from 'solid-js';
import { isServer, ssrElement } from 'solid-js/web';
import { followStore } from 'ooxml-ui/bindings';
import { createSolidBinding } from 'ooxml-ui/bindings/solid';
import {
	TEAMS_CONTRACT,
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

export type TeamsComponentProps = TeamsElementProps & {
	/** The class of `<teams-app>` (`className` works too). */
	class?: string | undefined;
	/** Receives the `TeamsHandle` once mounted: `<Teams ref={(h) => setTeams(h)} />`. */
	ref?: ((handle: TeamsHandle) => void) | undefined;
};

const binding = createSolidBinding<
	TeamsComponentProps,
	TeamsHandle,
	TeamsElementProps,
	MountedTeamsElement
>({
	// The contract's `state` puts the shared state store on the handle (`createTeamsState`).
	contract: TEAMS_CONTRACT,
	handle: TEAMS_HANDLE,
	handleOptions: TEAMS_HANDLE_OPTIONS,
	ref: 'ref',
	mount(host, options) {
		host.style.display = 'contents';
		return mountTeamsElement(host, options);
	},
	// Reading every prop here is what makes the effect track it; handlers are read at event time.
	options: (props) => {
		const { class: _class, ref: _ref, ...rest } = props;
		return { ...rest };
	},
});

/**
 * The full UI in a host `<div>`; use it as `<Teams ... />` or `{Teams(props)}` (no JSX transform
 * needed). Props are re-applied reactively, handlers are read at event time and `ref` receives the
 * `TeamsHandle`. `class` (or `className`) goes on `<teams-app>`, inside a `display: contents`
 * host. On the server it renders the empty host, which the browser claims while hydrating.
 */
export function Teams(props: TeamsComponentProps): HTMLDivElement {
	// The class goes on <teams-app>, where every binding puts it; the host <div> has no box.
	const merged = new Proxy(props, {
		get: (target, key) =>
			key === 'className'
				? (target.class ?? target.className)
				: key === 'class'
					? undefined
					: Reflect.get(target, key),
	});
	return binding(merged);
}

/**
 * The state of a client or a mounted `<Teams>` handle as a signal; it follows every client the
 * element starts and re-subscribes when `source()` changes.
 *
 *   const [teams, setTeams] = createSignal<TeamsHandle>();
 *   const state = createTeamsState(teams);   // <Teams ref={setTeams} ... />
 */
export function createTeamsState(
	source: Accessor<TeamsStateSource | null | undefined>,
): Accessor<TeamsState | null> {
	const [state, setState] = createSignal<TeamsState | null>(null, { equals: false });
	createEffect(() => {
		// A `Teams` handle carries the binding's shared state store; a client is its own source.
		onCleanup(followStore(teamsStateStore(source()), (value) => setState(value ?? null)));
	});
	return state;
}

/**
 * The raw primitive: a client for `options()`, recreated when it changes and destroyed with the
 * owner. `state()` is a signal that holds the latest snapshot.
 *
 *   const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
 */
export function createTeamsClient(options: () => TeamsClientOptions | null): {
	client: Accessor<TeamsClient | null>;
	state: Accessor<TeamsState | null>;
} {
	const [client, setClient] = createSignal<TeamsClient | null>(null);
	const [state, setState] = createSignal<TeamsState | null>(null, { equals: false });
	createEffect(() => {
		const opts = options();
		if (!opts) return;
		const created = createTeams(opts);
		setClient(created);
		setState(created.getState());
		const off = created.subscribe(() => setState(created.getState()));
		onCleanup(() => {
			off();
			created.destroy();
			setClient(null);
			setState(null);
		});
	});
	return { client, state };
}

/**
 * The standalone pieces of the app (channel list, messages, composer, pre-join, call controls,
 * call stage) over a client or a mounted `<Teams>` handle. Put `ref={blocks.ref('channels')}` on
 * your own element, or render `TeamsBlock({ blocks, kind: 'channels' })`.
 */
export function createTeamsBuildingBlocks(
	source: Accessor<TeamsBlockSource | null | undefined>,
	options: Accessor<TeamsBlockOptions> = () => ({}),
): {
	blocks: TeamsBlocks;
	ref: TeamsBlocks['ref'];
	state: Accessor<TeamsState | null>;
	client: Accessor<TeamsClient | null>;
} {
	const blocks = createTeamsBlocks(null, options());
	createEffect(() => blocks.setSource(source() ?? null));
	createEffect(() => blocks.update(options()));
	onCleanup(() => blocks.destroy());
	const state = createTeamsState(source);
	const client = (): TeamsClient | null => {
		state();
		const current = source();
		return !current ? null : 'element' in current ? current.client : current;
	};
	return { blocks, ref: blocks.ref, state, client };
}

/** One building block in a `<div>`. */
export function TeamsBlock(props: {
	blocks: { ref: TeamsBlocks['ref'] };
	kind: TeamsBlockKind;
	class?: string | undefined;
}): HTMLDivElement {
	if (isServer)
		return ssrElement('div', { class: props.class }, undefined, true) as unknown as HTMLDivElement;
	const host = document.createElement('div');
	createEffect(() => {
		host.className = props.class ?? '';
		const ref = props.blocks.ref(props.kind);
		ref(host);
		onCleanup(() => ref(null));
	});
	return host;
}
