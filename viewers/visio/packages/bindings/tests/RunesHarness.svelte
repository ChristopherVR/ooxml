<script lang="ts">
  import VisioViewer from '../src/VisioViewer.svelte';
  import { useVisioViewerState } from '../src/viewer-state.svelte';
  import type { ViewerHandle, VisioViewerMode } from '../src/common';
  let { onReady, onDirtyChange, onModeChange }: {
    onReady: (handle: ViewerHandle) => void;
    onDirtyChange: (dirty: boolean) => void;
    onModeChange: (mode: VisioViewerMode) => void;
  } = $props();
  let viewer = $state<ReturnType<typeof VisioViewer>>();
  const viewerState = useVisioViewerState(() => viewer);
  export function page(): number | null { return viewerState.current ? (viewerState.current.pageIndex as number) : null; }
</script>
<p data-page>{viewerState.current?.pageIndex ?? 'none'}</p>
<VisioViewer bind:this={viewer} {onReady} {onDirtyChange} {onModeChange} />
