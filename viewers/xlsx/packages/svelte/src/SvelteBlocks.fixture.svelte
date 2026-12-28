<script lang="ts">
	// Everything a host can hold of the editor, beside one it shows and hides (`svelte-blocks.test.ts`).
	import { normalizeAiPolicy, type AiWriteMode } from 'ooxml-core/ai';
	import { createWorkbook } from '@christophervr/xlsx-core';
	import { useExcelAssistant, useExcelCollaboration } from '../../bindings/src/svelte';
	import XlsxEditor from '../../bindings/src/XlsxEditor.svelte';
	import { useViewerBuildingBlocks } from './building-blocks';
	import SpreadsheetCanvas from './SpreadsheetCanvas.svelte';
	let { composed = false }: { composed?: boolean } = $props();
	const workbook = createWorkbook();
	let show = $state(true);
	let called = $state('none');
	let editor = $state<ReturnType<typeof XlsxEditor>>();
	// Changed in place, never replaced.
	const options = $state<{ mode: AiWriteMode; policy: ReturnType<typeof normalizeAiPolicy> }>({
		mode: 'review',
		policy: normalizeAiPolicy({}, []),
	});
	const oncollaborationchange = (next: { status: string }) => {
		called = next.status;
	};
	const blocks = useViewerBuildingBlocks({
		workbook,
		canEdit: true,
		onCollaborationChange: oncollaborationchange,
	});
	const target = () => (composed ? blocks.handle : editor?.element);
	export const sharing = useExcelCollaboration(target);
	export const assistant = useExcelAssistant(target, () => options);
	/** A neighbour in the same block, which leaves the page before the editor does. */
	export const neighbour = document.createElement('leaving-neighbour');
	const insert = (node: HTMLElement) => void node.append(neighbour);
	export function setShow(next: boolean) {
		show = next;
	}
	export function setMode(next: AiWriteMode) {
		options.mode = next;
	}
	export function setEditFiles(next: boolean) {
		options.policy.features.editFiles = next;
	}
</script>

<output data-testid="page">
	{called} {sharing.state.status}
	{composed ? blocks.collaboration.status : (editor?.editorState?.mode ?? 'none')}
</output>
{#if show}
	<div use:insert></div>
	{#if composed}
		<SpreadsheetCanvas {...blocks.canvasProps} />
	{:else}
		<XlsxEditor bind:this={editor} {workbook} {oncollaborationchange} />
	{/if}
{/if}
