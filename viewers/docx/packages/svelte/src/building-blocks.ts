import { onDestroy, untrack } from 'svelte';
import { derived, readable, type Readable } from 'svelte/store';
import { handlersWithin } from 'ooxml-ui/bindings/element-state';
import {
	createBuildingBlockSession,
	type BuildingBlockOptions,
	type CanvasProps,
} from '../../bindings/src/building-blocks';
export type { ReadAloudIssue, ReadAloudStart } from '../../bindings/src/building-blocks';
export type {
	BuildingBlockOptions,
	CanvasProps,
	WordNavigationProps,
	WordStatusProps,
	WordToolbarProps,
} from '../../bindings/src/building-blocks';
export {
	navigationControls,
	statusControls,
	toolbarControls,
	type Control,
	type ControlGroup,
} from '../../bindings/src/controls';
/** Call during component initialization. Pass a store for reactive options. */
export function createViewerBuildingBlocks(
	options: BuildingBlockOptions | Readable<BuildingBlockOptions> = {},
) {
	const session = createBuildingBlockSession();
	// Untracked: the canvas reports its last changes while Svelte removes the block it is in, where
	// Svelte refuses a tracked write to `$state`.
	const untracked = handlersWithin(untrack);
	const update = (next: BuildingBlockOptions) => session.update(untracked(next));
	const stopOptions = 'subscribe' in options ? options.subscribe(update) : undefined;
	if (!stopOptions) update(options as BuildingBlockOptions);
	const state = readable(session.state, (set) =>
		session.subscribe((next) => untrack(() => set(next))),
	);
	const destroy = () => {
		stopOptions?.();
		session.destroy();
	};
	onDestroy(destroy);
	return {
		canvasProps: session.canvasProps,
		handle: session.handle,
		toolbarProps: derived(state, (value) => value.toolbarProps),
		navigationProps: derived(state, (value) => value.navigationProps),
		statusProps: derived(state, (value) => value.statusProps),
		loading: derived(state, (value) => value.loading),
		error: derived(state, (value) => value.error),
		mode: derived(state, (value) => value.mode),
		dirty: derived(state, (value) => value.dirty),
		selection: derived(state, (value) => value.selection),
		collaboration: derived(state, (value) => value.collaboration),
		actions: derived(state, (value) => value.actions),
		update,
		destroy,
	};
}
/** Svelte action for hosts supplying their own canvas markup. */
export function documentCanvas(node: HTMLElement, props: CanvasProps) {
	let current = props;
	current.mount(node);
	return {
		update(next: CanvasProps) {
			if (next.mount !== current.mount) {
				current.mount(null);
				current = next;
				current.mount(node);
			}
		},
		destroy() {
			current.mount(null);
		},
	};
}

export { prepareWordToolbar } from '../../bindings/src/building-blocks';
export {
	WORD_BUILDING_BLOCK_ACTIONS,
	type WordBuildingBlockActionId,
	type WordBuildingBlockActions,
} from '../../bindings/src/building-blocks';
export {
	createBuildingBlockSession,
	type BuildingBlockState,
} from '../../bindings/src/building-blocks';
