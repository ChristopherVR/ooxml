// The Svelte half of the bindings: the neutral surface `XlsxEditor.svelte` needs, the theme and
// locale defaults over Svelte's context, and the collaboration and assistant helpers. Plain
// TypeScript (no `.svelte.ts` file to ship), so reactivity goes through `fromStore` and `toStore`.
import { getContext, onMount, setContext } from 'svelte';
import { fromStore, toStore } from 'svelte/store';
import type {
	AssistantBridge,
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import type {
	CollaborationCommands,
	EditorCollaborationState,
	FollowController,
} from 'ooxml-ui/bindings/collaboration';
import { svelteDefaults } from 'ooxml-ui/bindings/defaults';
import type { XlsxCollaborationOptions } from 'xlsx-web-component';
import { createExcelAssistant, createExcelCollaboration, type EditorHandle } from './index';

export * from './index';
export { resolveDefaults } from 'ooxml-ui/bindings/defaults';

/**
 * `setOfficeDefaults(() => ({ theme, locale, themeColors }))` in a layout component gives every
 * Office editor below it those values, live, where its own prop is not set. `getOfficeDefaults()`
 * returns a getter for the defaults in effect. Call both while a component initialises.
 */
export const { setOfficeDefaults, getOfficeDefaults } = svelteDefaults({ getContext, setContext });

/** The element to follow: `() => editor?.element` with `bind:this={editor}` on `$state`. */
export type EditorElementGetter = () => EditorHandle['element'] | null | undefined;

/** Runs `run` with the getter's value once mounted and after each change, until unmount. */
function watch<T>(get: () => T, run: (value: T) => void): void {
	onMount(() => toStore(get).subscribe(run));
}

/** The controller's snapshot as a reactive getter, following `element` until the component ends. */
function followed<S>(controller: FollowController<S>, element: EditorElementGetter): () => S {
	onMount(() => () => controller.release());
	watch(element, (target) => controller.follow(target));
	const state = fromStore<S>({
		subscribe(run) {
			run(controller.getSnapshot());
			return controller.subscribe(() => run(controller.getSnapshot()));
		},
	});
	return () => state.current;
}

/**
 * Collaboration for the host's own Share button, status and people list: a reactive `state` with
 * `join`, `leave` and `reconnect`. Call it while a component initialises. A remounted editor joins
 * the same room again, and unmounting the calling component does not leave the room. The
 * `collaboration` prop wins over `join`.
 *
 * ```svelte
 * let editor = $state();
 * const sharing = useExcelCollaboration(() => editor?.element);
 * ```
 */
export function useExcelCollaboration(
	element: EditorElementGetter,
): CollaborationCommands<XlsxCollaborationOptions> & { readonly state: EditorCollaborationState } {
	const controller = createExcelCollaboration();
	const read = followed(controller, element);
	const { join, leave, reconnect } = controller;
	return {
		get state() {
			return read();
		},
		join,
		leave,
		reconnect,
	};
}

/**
 * Bring your own assistant: a reactive `state` (`pending`, `mode`, ...) with `describe`, `call`,
 * `approve` and `reject`. `options` is a getter, so it may read `$state`. Call it while a component
 * initialises; unmounting that component rejects what is pending. An approved edit opens the
 * changed workbook, so undo history and selection are lost.
 */
export function useExcelAssistant(
	element: EditorElementGetter,
	options: () => EditorAssistantOptions = () => ({}),
): AssistantCommands & { readonly state: AssistantState; readonly bridge: AssistantBridge } {
	const assistant = createExcelAssistant(options());
	// Before following, so the editor opens under the current id and bridge.
	watch(options, (next) => assistant.update(next));
	const read = followed(assistant, element);
	const { describe, call, approve, reject } = assistant;
	return {
		get state() {
			return read();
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
