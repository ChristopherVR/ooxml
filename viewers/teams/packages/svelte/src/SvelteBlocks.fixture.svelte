<script lang="ts">
	// Everything a host can hold of the workspace, beside one it shows and hides
	// (`svelte-blocks.test.ts`).
	import { fromStore } from 'svelte/store';
	import { normalizeAiPolicy, type AiWriteMode } from 'ooxml-core/ai';
	import Teams from './Teams.svelte';
	import {
		useTeamsAssistant,
		useTeamsCollaboration,
		type TeamsHandle,
		type TeamsStateSource,
	} from './runtime';

	let show = $state(true);
	let clients = $state('none');
	let changes = $state(0);
	let app = $state<ReturnType<typeof Teams>>();
	let handle = $state.raw<TeamsHandle>();
	let source = $state.raw<TeamsStateSource | null>(null);
	// Changed in place, never replaced.
	const options = $state<{ mode: AiWriteMode; policy: ReturnType<typeof normalizeAiPolicy> }>({
		mode: 'review',
		policy: normalizeAiPolicy({}, []),
	});
	const stored = $derived(app ? fromStore(app.getStateStore()) : undefined);
	$effect(() => app?.subscribe(() => (changes += 1)));
	export const assistant = useTeamsAssistant(
		() => handle,
		() => options,
	);
	/** Read by the test alone, so outside any effect. */
	export const presence = useTeamsCollaboration(() => source);
	export const setShow = (next: boolean) => void (show = next);
	export const setSource = (next: TeamsStateSource | null) => void (source = next);
	export const setMode = (next: AiWriteMode) => void (options.mode = next);
	export const setEditFiles = (next: boolean) => void (options.policy.features.editFiles = next);
</script>

<output>{clients} {stored?.current?.user.name ?? 'none'} {changes > 0}</output>
{#if show}
	<Teams
		bind:this={app}
		bind:handle
		workspaceId="svelte-callbacks"
		userName="Ada"
		config={{ mode: 'local', iceServers: [] }}
		onclientchange={({ client }) => (clients = client ? 'client' : 'gone')}
	/>
{/if}
