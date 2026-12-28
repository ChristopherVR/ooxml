<script lang="ts">
	// One page of the shared feature tests (`features.test.ts`): the hooks beside a workspace.
	import { untrack } from 'svelte';
	import type { PageState } from '../../web-component/src/test-support/features';
	import Teams from './Teams.svelte';
	import {
		setOfficeDefaults,
		useTeamsAssistant,
		useTeamsCollaboration,
		type TeamsHandle,
	} from './runtime';

	let { initial }: { initial: PageState } = $props();
	let page = $state.raw(untrack(() => initial));
	if (untrack(() => initial.defaults)) setOfficeDefaults(() => page.defaults ?? {});

	let handle = $state.raw<TeamsHandle>();
	const presence = useTeamsCollaboration(() => handle);
	const assistant = useTeamsAssistant(
		() => handle,
		() => page.assistant,
	);

	export const set = (patch: Partial<PageState>) => void (page = { ...page, ...patch });
	export const getPresence = () => presence.state;
	export const getAssistant = () => ({ ...assistant, state: assistant.state });
</script>

<output>
	{presence.state.status} {presence.state.people.length} {assistant.state.pending.length}
</output>
{#if page.show}
	<Teams bind:handle {...page.props} />
{/if}
