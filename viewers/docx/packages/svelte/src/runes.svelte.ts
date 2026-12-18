/// <reference types="svelte" />
// Svelte 5 runes over the editor's state and the building blocks: call these during component
// initialisation; each value is a getter on a `$state` cell, so markup and `$derived` track it, and
// the subscription ends with the component. Shipped as `docx-svelte-viewer/runes`.
// Writes are untracked: an editor leaving the page still reports its last changes while Svelte removes
// the block it is in, where Svelte refuses a tracked write.
import { untrack } from 'svelte';
import {
	createBuildingBlockSession,
	createWordAssistant,
	createWordCollaboration,
	createWordEditorState,
	handlersWithin,
	readAssistantOptions,
	type BuildingBlockOptions,
	type BuildingBlockState,
	type EditorAssistantOptions,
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
		const stop = state.subscribe((value) => untrack(() => (current = value)));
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

/** What the hooks below follow: the element, or the `handle` of the building blocks. */
type EditorTarget = () => EditorHandle['element'] | EditorHandle | undefined | null;

/** The kit's controllers as runes: the snapshot in a `$state` cell, the target from `element()`. */
function follow<S>(
	controller: {
		subscribe(onChange: () => void): () => void;
		getSnapshot(): S;
		follow(target: unknown): void;
		release(): void;
	},
	element: EditorTarget,
): () => S {
	let state = $state.raw(controller.getSnapshot());
	$effect(() => {
		const stop = controller.subscribe(() => untrack(() => (state = controller.getSnapshot())));
		state = controller.getSnapshot();
		return () => {
			stop();
			controller.release();
		};
	});
	$effect(() => {
		const target = element();
		untrack(() => controller.follow(target));
	});
	return () => state;
}

/**
 * Collaboration for your own Share button and people list. Pass a getter for the element
 * (`() => editor?.element`) or for the building blocks' handle (`() => blocks.handle`). `state` is the status, `peers`, `owner` and `error`, beside
 * `join({ roomId })`, `leave()` and `reconnect()`. The `collaboration` prop wins over `join`. A
 * remounted editor joins its room again; destroying the calling component does not leave it.
 */
export function useWordCollaboration(element: EditorTarget) {
	const controller = createWordCollaboration();
	const state = follow(controller, element);
	const { join, leave, reconnect } = controller;
	return {
		get state() {
			return state();
		},
		join,
		leave,
		reconnect,
	};
}

/**
 * Bring your own assistant. Pass a getter for the element (`() => editor?.element`); hand
 * `describe()` to your model and its tool calls to `call()`, and show `state.pending` for a person to
 * `approve` or `reject`. The document is unchanged until then. An approved edit loads the changed
 * document, so the undo history is lost; an editor in a live room refuses edits. `options` is a
 * getter, so it may read `$state`. Destroying the calling component rejects what is pending.
 */
export function useWordAssistant(
	element: EditorTarget,
	options: () => EditorAssistantOptions = () => ({}),
) {
	const assistant = createWordAssistant(untrack(options));
	$effect(() => {
		const next = readAssistantOptions(options());
		untrack(() => assistant.update(next));
	});
	const state = follow(assistant, element);
	const { describe, call, approve, reject } = assistant;
	return {
		get state() {
			return state();
		},
		describe,
		call,
		approve,
		reject,
		get bridge() {
			return assistant.bridge;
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
	const untracked = handlersWithin(untrack);
	const stop = session.subscribe((next) => untrack(() => (state = next)));
	$effect.pre(() => {
		session.update(untracked(options()));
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
