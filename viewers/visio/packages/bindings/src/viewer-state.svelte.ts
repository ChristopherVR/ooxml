import type { ReadableState } from 'ooxml-ui/bindings/element-state';
import type { ViewerState } from './common';

/** What the runes helper needs from a bound `<VisioViewer>`: its state store. */
export interface VisioViewerStateSource {
	getState(): ReadableState<ViewerState>;
}

/**
 * Runes: the viewer state of a bound `<VisioViewer>` (`bind:this`) as an object whose `current`
 * is reactive. Call it during component initialisation with a getter, so a viewer bound later or
 * replaced is followed; `current` is `null` until the viewer mounts and after it unmounts. Do not
 * name the result `state`: Svelte would read `$state` as that store, not the rune.
 *
 * ```svelte
 * let viewer = $state<VisioViewer>();
 * const viewerState = useVisioViewerState(() => viewer);
 * <p>Page {(viewerState.current?.pageIndex ?? 0) + 1}</p>
 * ```
 */
export function useVisioViewerState(viewer: () => VisioViewerStateSource | undefined): {
	readonly current: ViewerState | null;
} {
	let current = $state.raw<ViewerState | null>(null);
	$effect(() => {
		const bound = viewer();
		if (!bound) {
			current = null;
			return;
		}
		return bound.getState().subscribe((value) => (current = value));
	});
	return {
		get current() {
			return current;
		},
	};
}
