import { untrack } from 'svelte';
import { readable, type Readable } from 'svelte/store';
import { followStore, type StateStore } from 'ooxml-ui/bindings';
import {
	createTeams,
	teamsStateStore,
	type TeamsClient,
	type TeamsClientOptions,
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

export type { TeamsClient, TeamsClientOptions, TeamsState } from 'teams-viewer';

/**
 * The raw store: subscribe to get the latest state snapshot (`null` until connected). The client
 * lives as long as the store has subscribers; its actions are on `client()`.
 *
 *   const teams = teamsStore({ workspaceId: 'acme', user, config });
 *   $teams?.channels   // reactive
 *   teams.client()?.send({ text: 'hi' })
 */
export function teamsStore(options: TeamsClientOptions): Readable<TeamsState | null> & {
	client: () => TeamsClient | null;
} {
	let current: TeamsClient | null = null;
	const store = readable<TeamsState | null>(null, (set) => {
		const created = createTeams(options);
		current = created;
		set(created.getState());
		const off = created.subscribe(() => set(created.getState()));
		return () => {
			off();
			created.destroy();
			current = null;
		};
	});
	return { subscribe: store.subscribe, client: () => current };
}

/**
 * `followStore` for a store that may change while Svelte updates a block: a workspace inside `{#if}`
 * reports that it stopped as Svelte removes it, where writing reactive state is an error unless it
 * is untracked.
 */
export const followUntracked = <S>(
	store: StateStore<S>,
	set: (value: S | null) => void,
): (() => void) => followStore(store, (value) => untrack(() => set(value)));

/**
 * The state of a client or of a mounted `Teams` (its `handle`, from `bind:handle`) as a store. With
 * a handle it follows every client the element starts.
 *
 *   let handle = $state();   // <Teams bind:handle ... />
 *   const state = $derived(handle ? fromStore(teamsState(handle)) : null);   // state?.current
 *
 * In a component, `<Teams bind:state />` is simpler.
 */
export function teamsState(source: TeamsStateSource): Readable<TeamsState | null> {
	// A `Teams` handle carries the binding's shared state store; a client is its own source.
	const store = teamsStateStore(source);
	return readable<TeamsState | null>(store.getSnapshot() ?? null, (set) =>
		followUntracked(store, (value) => set(value ?? null)),
	);
}

/**
 * The standalone pieces of the app (channel list, messages, composer, pre-join, call controls,
 * call stage). Follow a client or a mounted `Teams` handle with `setSource`, and place each with
 * the `teamsBlock` action: `<div use:teamsBlock={{ blocks, kind: 'channels' }}></div>`.
 * Call `destroy()` when the component goes away (`onDestroy`).
 */
export function teamsBuildingBlocks(
	source: TeamsBlockSource | null = null,
	options: TeamsBlockOptions = {},
): TeamsBlocks {
	return createTeamsBlocks(source, options);
}

/** Svelte action: renders one building block inside the node. */
export function teamsBlock(
	node: HTMLElement,
	params: { blocks: Pick<TeamsBlocks, 'mount'>; kind: TeamsBlockKind },
): { update(next: typeof params): void; destroy(): void } {
	let release = params.blocks.mount(params.kind, node);
	return {
		update(next) {
			release();
			release = next.blocks.mount(next.kind, node);
		},
		destroy: () => release(),
	};
}
