import { untrack } from 'svelte';
import {
	createEditorAssistant,
	readAssistantOptions,
	type AssistantBridge,
	type AssistantCommands,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import {
	createEditorCollaboration,
	type CollaborationCommands,
	type EditorCollaborationState,
	type FollowController,
} from 'ooxml-ui/bindings/collaboration';
import type { ReadableState } from 'ooxml-ui/bindings/element-state';
import type { VisioCollaborationOptions, VisioViewerElement } from 'ooxml-ui/visio';
import type { ViewerHandle, ViewerState } from './common';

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
		return bound.getState().subscribe((value) => untrack(() => (current = value)));
	});
	return {
		get current() {
			return current;
		},
	};
}

/** What the hooks below follow: a bound `<VisioViewer>`, its handle, or a `<visio-viewer>`. */
export type VisioViewerTarget =
	| { getHandle(): ViewerHandle }
	| ViewerHandle
	| VisioViewerElement
	| null
	| undefined;

/** The controller's state as a rune, kept on the viewer `target` returns until the owner is destroyed. */
function followViewer<S>(controller: FollowController<S>, target: () => VisioViewerTarget) {
	let state = $state.raw(controller.getSnapshot());
	$effect(() => {
		// Untracked: hiding the viewer in an `{#if}` notifies while Svelte runs that block, where it
		// refuses a tracked write.
		const stop = controller.subscribe(() => untrack(() => (state = controller.getSnapshot())));
		state = controller.getSnapshot();
		return () => {
			stop();
			controller.release();
		};
	});
	$effect(() => {
		const viewer = target();
		untrack(() => controller.follow(viewer && 'getHandle' in viewer ? viewer.getHandle() : viewer));
	});
	return () => state;
}

/**
 * Runes: collaboration of a bound `<VisioViewer>`, for a host's own Share button and people list:
 * a reactive `state` (`status`, `owner`, `peers`, `error`...) with `join`, `leave` and `reconnect`.
 * Call it during component initialisation with a getter. The `collaboration` prop wins over `join`,
 * a remounted viewer joins its room again, and destroying the calling component does not leave it.
 *
 * ```svelte
 * let viewer = $state<VisioViewer>();
 * const sharing = useVisioCollaboration(() => viewer);
 * <button onclick={() => sharing.join({ roomId: 'plan' })}>{sharing.state.status}</button>
 * ```
 */
export function useVisioCollaboration(
	viewer: () => VisioViewerTarget,
): CollaborationCommands<VisioCollaborationOptions> & { readonly state: EditorCollaborationState } {
	const controller = createEditorCollaboration<VisioCollaborationOptions>();
	const state = followViewer(controller, viewer);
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
 * Runes: bring your own assistant for a bound `<VisioViewer>`. `describe` lists the Visio tools for
 * your model, `call` runs one, and each edit waits in `state.pending` until `approve` or `reject`.
 * It makes no network request. An approved edit loads the drawing again, so undo history is lost.
 * `options` may read runes. Destroying the calling component rejects what is pending.
 */
export function useVisioAssistant(
	viewer: () => VisioViewerTarget,
	options: () => EditorAssistantOptions = () => ({}),
): AssistantCommands & { readonly state: AssistantState; readonly bridge: AssistantBridge } {
	const assistant = createEditorAssistant('visio', untrack(options));
	$effect(() => {
		const next = readAssistantOptions(options());
		untrack(() => assistant.update(next));
	});
	const state = followViewer(assistant, viewer);
	const { describe, call, approve, reject } = assistant;
	return {
		get state() {
			return state();
		},
		get bridge() {
			return assistant.bridge;
		},
		describe,
		call,
		approve,
		reject,
	};
}
