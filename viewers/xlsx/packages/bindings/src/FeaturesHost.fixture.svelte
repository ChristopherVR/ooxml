<script lang="ts">
	// Test host: the defaults, the editor and both helpers in one component, as an application has them.
	import type { EditorAssistantOptions, OfficeDefaults } from './common';
	import {
		useExcelAssistant,
		useExcelCollaboration,
		type EditorHandle,
		type EditorProps,
	} from './svelte';
	import XlsxEditor, { getOfficeDefaults, setOfficeDefaults } from './XlsxEditor.svelte';
	type Props = {
		show?: boolean;
		defaults?: OfficeDefaults | undefined;
		editorProps?: EditorProps;
		assistantOptions?: EditorAssistantOptions;
	};
	let { show = true, defaults, editorProps = {}, assistantOptions = {} }: Props = $props();
	const below = getOfficeDefaults();
	// svelte-ignore state_referenced_locally
	if (defaults) setOfficeDefaults(() => defaults ?? {});
	let editor = $state<{ readonly element: EditorHandle['element'] | undefined }>();
	export const sharing = useExcelCollaboration(() => editor?.element);
	export const assistant = useExcelAssistant(
		() => editor?.element,
		() => assistantOptions,
	);
</script>

<p data-testid="status">
	{sharing.state.status} {assistant.state.pending.length} {below().locale ?? 'none'}
</p>
{#if show}<XlsxEditor bind:this={editor} {...editorProps} />{/if}
