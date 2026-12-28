<script lang="ts">
	import { EDITOR_CHROME_CSS, observeEditorChromeState } from 'ooxml-ui/pptx';

	// The shared chrome sheet, plus the observer that writes the state attributes it selects on.
	let style: HTMLElement | undefined = $state();
	$effect(() => (style ? observeEditorChromeState(style) : undefined));
</script>

<svelte:element this={'style'} bind:this={style} data-pptx-editor-styles="">
	{EDITOR_CHROME_CSS}
</svelte:element>
