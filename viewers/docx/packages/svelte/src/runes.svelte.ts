/// <reference types="svelte" />
// Svelte 5 runes over the editor's state and the building blocks: call these during component
// initialisation; each value is a getter on a `$state` cell, so markup and `$derived` track it, and
// the subscription ends with the component. Shipped as `docx-svelte-viewer/runes`.
import {
	createBuildingBlockSession,
	createWordEditorState,
	type BuildingBlockOptions,
	type BuildingBlockState,
	type EditorHandle,
	type WordEditorState,
} from './runtime';

/**
 * The editor's reactive state. Pass a getter for the element (`() => editor?.element` with
 * `bind:this`, or a `$state` holding a `<docx-editor>`): `current` is `null` until it exists and
 * after it is gone.
 */
export function useWordEditorState(element: () => EditorHandle['element'] | undefined | null): {
	readonly current: WordEditorState | null;
} {
	let current = $state.raw<WordEditorState | null>(null);
	$effect(() => {
		const target = element();
		if (!target) {
			current = null;
			return;
		}
		const state = createWordEditorState(target);
		const stop = state.subscribe((value) => (current = value));
		return () => {
			stop();
			state.dispose();
			current = null;
		};
	});
	return {
		get current() {
			return current;
		},
	};
}

/**
 * The building blocks with runes: `options` is a getter, so the session follows the props and
 * `$state` it reads. Every field is a live getter (`blocks.dirty`, `blocks.actions.availability`).
 */
export function useViewerBuildingBlocks(options: () => BuildingBlockOptions = () => ({})) {
	const session = createBuildingBlockSession();
	let state = $state.raw<BuildingBlockState>(session.state);
	const stop = session.subscribe((next) => (state = next));
	$effect.pre(() => {
		session.update(options());
	});
	$effect(() => () => {
		stop();
		session.destroy();
	});
	return {
		canvasProps: session.canvasProps,
		handle: session.handle,
		get toolbarProps() {
			return state.toolbarProps;
		},
		get navigationProps() {
			return state.navigationProps;
		},
		get statusProps() {
			return state.statusProps;
		},
		get loading() {
			return state.loading;
		},
		get error() {
			return state.error;
		},
		get mode() {
			return state.mode;
		},
		get dirty() {
			return state.dirty;
		},
		get selection() {
			return state.selection;
		},
		get collaboration() {
			return state.collaboration;
		},
		get actions() {
			return state.actions;
		},
	};
}
