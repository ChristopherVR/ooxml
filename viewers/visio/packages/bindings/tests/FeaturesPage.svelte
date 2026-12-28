<script lang="ts">
	import VisioViewer from '../src/VisioViewer.svelte';
	import { getOfficeDefaults } from '../src/svelte-features';
	import { useVisioAssistant, useVisioCollaboration } from '../src/viewer-state.svelte';
	import type { PageConfig } from './feature-pages';
	let { config }: { config: PageConfig } = $props();
	let viewer = $state<ReturnType<typeof VisioViewer>>();
	const sharing = useVisioCollaboration(() => viewer);
	const assistant = useVisioAssistant(
		() => viewer,
		() => config.assistant ?? {},
	);
	const defaults = getOfficeDefaults();
	export function hooks() {
		return { sharing, assistant };
	}
</script>

<p>{sharing.state.status} {assistant.state.pending.length} {defaults().locale ?? 'none'}</p>
{#if config.show !== false}<VisioViewer bind:this={viewer} {...config.props} />{/if}
