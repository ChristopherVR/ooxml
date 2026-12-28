<script lang="ts">
	// The Svelte host (see `feature-host.ts`): the runes hooks beside the editor, which takes the
	// defaults this component sets.
	import { untrack } from 'svelte';
	import { useWordAssistant, useWordCollaboration } from '../../../svelte/src/runes.svelte';
	import WordEditor, { getOfficeDefaults, setOfficeDefaults } from '../WordEditor.svelte';
	import type { FeatureHost, HostProps } from './feature-host';
	let {
		initial,
		ready,
	}: { initial: HostProps; ready: (host: Omit<FeatureHost, 'destroy'>) => void } = $props();
	let current = $state.raw(untrack(() => initial));
	let editor = $state<ReturnType<typeof WordEditor>>();
	untrack(() => {
		if (initial.defaults) setOfficeDefaults(() => current.defaults ?? {});
	});
	const defaults = getOfficeDefaults();
	const sharing = useWordCollaboration(() => editor?.element);
	const tools = useWordAssistant(
		() => editor?.element,
		() => current.assistant ?? {},
	);
	untrack(() =>
		ready({
			collaboration: () => sharing.state,
			sharing,
			assistant: () => tools.state,
			tools,
			defaults,
			set: (patch) => {
				current = { ...current, ...patch };
			},
		}),
	);
</script>

{#if current.show}
	<WordEditor
		bind:this={editor}
		theme={current.theme}
		locale={current.locale}
		clockDefaults={current.clockDefaults}
		documentModel={current.documentModel}
		collaboration={current.collaboration}
	/>
{/if}
