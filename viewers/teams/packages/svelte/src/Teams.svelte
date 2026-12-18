<script lang="ts">
	import { onMount } from 'svelte';
	import {
		mountTeamsElement,
		svelteTeamsOptions,
		type MountedTeamsElement,
		type TeamsHandle,
		type TeamsSvelteProps,
	} from './runtime';

	// `class` (or `className`) goes on <teams-app>, inside a `display: contents` host. Callbacks:
	// `onready` or `onReady`.
	// `bind:handle` (or `bind:this` and the exported functions) gives the TeamsHandle.
	let { handle = $bindable(), ...props }: TeamsSvelteProps = $props();
	let host: HTMLDivElement | undefined = $state();
	let mounted: MountedTeamsElement | undefined;

	const options = () => svelteTeamsOptions(props);

	onMount(() => {
		mounted = mountTeamsElement(host!, options());
		handle = mounted as TeamsHandle;
		return () => {
			mounted?.destroy();
			mounted = undefined;
			handle = undefined;
		};
	});
	$effect(() => {
		const next = options();
		mounted?.update(next);
	});

	const need = (): MountedTeamsElement => {
		if (!mounted) throw new Error('Teams is not mounted');
		return mounted;
	};
	export const getHandle = (): TeamsHandle | undefined => mounted;
	export const getClient = () => mounted?.client ?? null;
	export const getElement = () => mounted?.element;
	export const getState: TeamsHandle['getState'] = () => mounted?.getState() ?? null;
	export const subscribe: TeamsHandle['subscribe'] = (listener) => need().subscribe(listener);
	export const connect: TeamsHandle['connect'] = () => need().connect();
	export const disconnect: TeamsHandle['disconnect'] = () => mounted?.disconnect();
	export const selectChannel: TeamsHandle['selectChannel'] = (id) => need().selectChannel(id);
	export const send: TeamsHandle['send'] = async (input) => need().send(input);
	export const startCall: TeamsHandle['startCall'] = (id) => need().startCall(id);
	export const leaveCall: TeamsHandle['leaveCall'] = () => mounted?.leaveCall();
	export const previewContent: TeamsHandle['previewContent'] = (detail) =>
		need().previewContent(detail);
	export const focus: TeamsHandle['focus'] = () => mounted?.focus();
</script>

<div bind:this={host} style="display:contents"></div>
