<script lang="ts">
	// Test host for `useViewerBuildingBlocks`: reads its state as runes, without a `$` store prefix.
	import type { Workbook } from '@christophervr/xlsx-core';
	import { useViewerBuildingBlocks } from './building-blocks';
	import SpreadsheetCanvas from './SpreadsheetCanvas.svelte';
	let { workbook, canEdit = true }: { workbook: Workbook; canEdit?: boolean } = $props();
	const blocks = useViewerBuildingBlocks();
	let editable = $state(true);
	$effect.pre(() => {
		editable = canEdit;
	});
	$effect(() => blocks.update({ workbook, canEdit: editable }));
	export function lock() {
		editable = false;
	}
	export const handle = blocks.handle;
</script>

<p data-testid="state">
	{blocks.toolbarProps?.canEdit ? 'editable' : 'locked'} {blocks.availability?.bold?.reason ?? 'ok'}
</p>
<SpreadsheetCanvas {...blocks.canvasProps} />
