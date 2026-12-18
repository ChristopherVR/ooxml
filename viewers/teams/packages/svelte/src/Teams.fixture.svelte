<script lang="ts">
	// A host that shows and hides the workspace and reads its state (`Teams.test.ts`).
	import Teams from './Teams.svelte';
	import { teamsState, type TeamsHandle, type TeamsState } from './runtime';

	let show = $state(true);
	let state = $state.raw<TeamsState | null>(null);
	let handle = $state.raw<TeamsHandle>();
	let stored = $state.raw<TeamsState | null>(null);
	$effect(() => (handle ? teamsState(handle).subscribe((value) => (stored = value)) : undefined));

	export const setShow = (next: boolean) => void (show = next);
</script>

<output>{state?.user.name ?? 'none'} {stored?.user.name ?? 'none'}</output>
{#if show}
	<Teams
		bind:state
		bind:handle
		workspaceId="svelte-block"
		userName="Ada"
		config={{ mode: 'local', iceServers: [] }}
	/>
{/if}
