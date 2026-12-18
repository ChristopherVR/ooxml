<script lang="ts">
	import { onMount, untrack } from 'svelte';
	import {
		TEAMS_CONTRACT,
		TEAMS_HANDLE,
		TEAMS_HANDLE_OPTIONS,
		createBindingController,
		followStore,
		getOfficeDefaults,
		handlersWithin,
		mountTeamsElement,
		readableState,
		svelteTeamsOptions,
		type MountedTeamsElement,
		type TeamsElementProps,
		type TeamsHandle,
		type TeamsState,
		type TeamsSvelteProps,
	} from './runtime';

	// `class` (or `className`) goes on <teams-app>, inside a `display: contents` host. Callbacks:
	// `onready` or `onReady`. `bind:handle` gives the TeamsHandle, `bind:state` the workspace state
	// on screen (a rune-friendly snapshot, `null` before mount and while no client runs); `bind:this`
	// gives the exported functions below.
	let { handle = $bindable(), state: shown = $bindable(null), ...props }: TeamsSvelteProps = $props();
	let host: HTMLDivElement | undefined = $state();

	const controller = createBindingController<
		TeamsElementProps,
		TeamsHandle,
		MountedTeamsElement,
		unknown,
		TeamsState | null
	>({
		handle: TEAMS_HANDLE,
		handleOptions: TEAMS_HANDLE_OPTIONS,
		mount: (target, options) => mountTeamsElement(target, options),
		contract: TEAMS_CONTRACT,
	});
	// `setOfficeDefaults` in a component above supplies `locale` and `theme` where the prop is left out;
	// Teams has no colour option, so it ignores `themeColors`.
	const defaults = getOfficeDefaults();
	// The element leaves the page while Svelte updates the block it is in and reports it there, where
	// an assignment to reactive state is an error unless it is untracked: so is everything that
	// reaches the host, its callbacks, the state store and `subscribe`.
	const untracked = handlersWithin(untrack);
	const options = () => untracked(svelteTeamsOptions(props, defaults()));

	onMount(() => {
		const stop = followStore(controller.state, (value) =>
			untrack(() => (shown = value ?? null)),
		);
		controller.mount(host!, options());
		handle = controller.handle;
		return () => {
			stop();
			controller.destroy();
			handle = undefined;
			shown = null;
		};
	});
	$effect(() => {
		controller.update(options());
	});

	const live = (): TeamsHandle => controller.handle;
	export const getHandle = (): TeamsHandle | undefined =>
		controller.binding ? controller.handle : undefined;
	/** A Svelte store of the state (`$store`, or `fromStore(...)` with runes). */
	export const getStateStore = () => readableState(controller.state, untrack);
	export const getClient = () => live().client;
	export const getElement = () => (controller.binding ? live().element : undefined);
	export const getState: TeamsHandle['getState'] = () => live().getState() ?? null;
	export const subscribe: TeamsHandle['subscribe'] = (listener) =>
		live().subscribe(() => untrack(listener));
	export const connect: TeamsHandle['connect'] = () => live().connect();
	export const disconnect: TeamsHandle['disconnect'] = () => live().disconnect();
	export const selectChannel: TeamsHandle['selectChannel'] = (id) => live().selectChannel(id);
	export const send: TeamsHandle['send'] = (input) => live().send(input);
	export const startCall: TeamsHandle['startCall'] = (id) => live().startCall(id);
	export const leaveCall: TeamsHandle['leaveCall'] = () => live().leaveCall();
	export const previewContent: TeamsHandle['previewContent'] = (detail) =>
		live().previewContent(detail);
	export const focus: TeamsHandle['focus'] = () => live().focus();
</script>

<div bind:this={host} style="display:contents"></div>
