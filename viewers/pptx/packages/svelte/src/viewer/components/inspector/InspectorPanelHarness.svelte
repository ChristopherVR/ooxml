<script lang="ts">
	/** Test harness: the inspector inside a viewer with a host customisation. */
	import type { ResolvedCustomization } from 'ooxml-ui/pptx';

	import type { EditorState } from '../../editor/editor-state.svelte';
	import type { ChromeUiState } from '../../state/chrome-ui.svelte';
	import {
		provideViewerCustomization,
		useViewerCustomization,
	} from '../../state/viewer-customization.svelte';
	import InspectorPanel from './InspectorPanel.svelte';

	const {
		editor,
		ui,
		resolved,
	}: { editor: EditorState; ui: ChromeUiState; resolved: ResolvedCustomization } = $props();

	const none = useViewerCustomization();
	provideViewerCustomization({
		...none,
		get resolved() {
			return resolved;
		},
	});
</script>

<InspectorPanel {editor} {ui} />
