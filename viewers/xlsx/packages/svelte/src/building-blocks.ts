import { onDestroy } from 'svelte';
import { fromStore, writable } from 'svelte/store';
import {
	createBuildingBlockSession,
	emptyBuildingBlockState,
	type BuildingBlockOptions,
} from '../../bindings/src/building-blocks';
export type {
	BuildingBlockOptions,
	BuildingBlockState,
	SpreadsheetToolbarProps,
} from '../../bindings/src/building-blocks';
export { toolbarModel, selectReference, runBlockAction } from '../../bindings/src/building-blocks';
/** Create during component initialization; use $blocks for state and $effect(() => blocks.update(options)). */
export function createViewerBuildingBlocks(initial: BuildingBlockOptions = {}) {
	const store = writable(emptyBuildingBlockState());
	const session = createBuildingBlockSession(store.set);
	session.update(initial);
	onDestroy(session.destroy);
	return {
		subscribe: store.subscribe,
		update: session.update,
		handle: session.handle,
		canvasProps: { mount: session.mount },
		destroy: session.destroy,
	};
}

/**
 * The runes form of `createViewerBuildingBlocks`: the same engine, with the state as reactive
 * properties (`blocks.toolbarProps`, `blocks.loading`, `blocks.availability`, ...) read without a
 * `$` store prefix. Call it during component initialisation and forward reactive options with
 * `$effect(() => blocks.update({ workbook, canEdit }))`.
 */
export function useViewerBuildingBlocks(initial: BuildingBlockOptions = {}) {
	const blocks = createViewerBuildingBlocks(initial);
	const current = fromStore(blocks);
	const read = () => current.current;
	return {
		get state() {
			return read();
		},
		get toolbarProps() {
			return read().toolbarProps;
		},
		get loading() {
			return read().loading;
		},
		get error() {
			return read().error;
		},
		get mode() {
			return read().mode;
		},
		get dirty() {
			return read().dirty;
		},
		get selection() {
			return read().selection;
		},
		get collaboration() {
			return read().collaboration;
		},
		get editError() {
			return read().editError;
		},
		get availability() {
			return read().availability;
		},
		update: blocks.update,
		handle: blocks.handle,
		canvasProps: blocks.canvasProps,
		destroy: blocks.destroy,
	};
}

export { prepareBlock } from '../../bindings/src/block-theme';
