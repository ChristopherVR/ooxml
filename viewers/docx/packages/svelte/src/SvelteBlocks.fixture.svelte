<script lang="ts">
	// Everything a host can hold of the editor, beside one it shows and hides (`svelte-blocks.test.ts`).
	import { fromStore } from 'svelte/store';
	import { normalizeAiPolicy, type AiWriteMode } from 'ooxml-core/ai';
	import WordEditor from '../../bindings/src/WordEditor.svelte';
	import DocumentCanvas from './DocumentCanvas.svelte';
	import { createViewerBuildingBlocks } from './building-blocks';
	import {
		useViewerBuildingBlocks,
		useWordAssistant,
		useWordCollaboration,
		useWordEditorState,
	} from './runes.svelte';
	let { composed = false }: { composed?: boolean } = $props();
	let show = $state(true);
	let called = $state('none');
	let storeCalled = $state('none');
	let editor = $state<ReturnType<typeof WordEditor>>();
	// Changed in place, never replaced.
	const options = $state<{ mode: AiWriteMode; policy: ReturnType<typeof normalizeAiPolicy> }>({
		mode: 'review',
		policy: normalizeAiPolicy({}, []),
	});
	const blocks = useViewerBuildingBlocks(() => ({
		canEdit: true,
		onCollaborationChange: (next) => {
			called = next.status;
		},
	}));
	const stores = createViewerBuildingBlocks({
		canEdit: true,
		onCollaborationChange: (next) => {
			storeCalled = next.status;
		},
	});
	const collaboration = stores.collaboration;
	const target = () => (composed ? blocks.handle : editor?.element);
	export const sharing = useWordCollaboration(target);
	export const assistant = useWordAssistant(target, () => options);
	const live = useWordEditorState(() => editor?.element);
	const stored = $derived(editor ? fromStore(editor.getState()) : undefined);
	export const storesHandle = stores.handle;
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
	{called} {sharing.state.status} {live.current?.collaboration.status ?? 'none'}
	{stored?.current?.collaboration.status ?? 'none'}
</output>
<output data-testid="blocks">
	{called} {sharing.state.status} {blocks.collaboration?.status ?? 'none'} {storeCalled}
	{$collaboration?.status ?? 'none'}
</output>
{#if show}
	{#if composed}
		<DocumentCanvas {...blocks.canvasProps} />
		<DocumentCanvas {...stores.canvasProps} />
	{:else}
		<WordEditor bind:this={editor} oncollaborationchange={(next) => (called = next.status)} />
	{/if}
{/if}
