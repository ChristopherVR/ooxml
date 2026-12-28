<script lang="ts">
	// Everything a host can hold of the viewer, beside one it shows and hides (`svelte-blocks.test.ts`).
	import { fromStore } from 'svelte/store';
	import { normalizeAiPolicy, type AiWriteMode } from 'ooxml-core/ai';
	import { createViewerBuildingBlocks } from './building-blocks';
	import VisioViewer from '../../bindings/src/VisioViewer.svelte';
	import {
		useVisioAssistant,
		useVisioCollaboration,
		useVisioViewerState,
	} from '../../bindings/src/viewer-state.svelte';
	let show = $state(true);
	let zooms = $state(0);
	let events = $state(0);
	let viewer = $state<ReturnType<typeof VisioViewer>>();
	// Changed in place, never replaced.
	const options = $state<{ mode: AiWriteMode; policy: ReturnType<typeof normalizeAiPolicy> }>({
		mode: 'review',
		policy: normalizeAiPolicy({}, []),
	});
	export const sharing = useVisioCollaboration(() => viewer);
	export const assistant = useVisioAssistant(
		() => viewer,
		() => options,
	);
	// Any store will do, not only the viewer's own.
	const live = useVisioViewerState(() => {
		const controller = viewer?.getHandle().controller;
		return (
			controller && {
				getState: () => ({
					subscribe(run) {
						run(controller.state);
						return controller.subscribe(run);
					},
				}),
			}
		);
	});
	const blocks = createViewerBuildingBlocks({ canEdit: true });
	const blockState = blocks.state;
	export const blockController = blocks.controller;
	const stored = $derived(viewer ? fromStore(viewer.getState()) : undefined);
	/** A neighbour in the same block that changes the viewer as it goes, before the viewer itself. */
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

<output>
	{zooms} {events} {live.current?.zoom ?? 'none'} {stored?.current?.zoom ?? 'none'}
	{$blockState.zoom} {sharing.state.status}
</output>
{#if show}
	<div use:insert></div>
	<VisioViewer
		bind:this={viewer}
		onZoomChange={() => {
			zooms += 1;
		}}
		events={{
			'zoom-change': () => {
				events += 1;
			},
		}}
	/>
{/if}
