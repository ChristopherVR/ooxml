// `ooxml-ui/bindings/element-state`: a binding's state for code that has no component factory of the kit:
// plain JavaScript (`createElementState`), Svelte stores (`readableState`) and a handle that is
// still to come (`handleState`). `handlersWithin` is here as well: only Svelte bindings need it.
import type { CallWithin } from './handlers-within';
import { createStateStore, followStore, stateOf, type StateSpec, type StateStore } from './state';

export { handlersWithin, type CallWithin } from './handlers-within';

/** A Svelte store over a state store: `$state` in a component, `fromStore(...)` in runes. */
export interface ReadableState<S> {
	subscribe(run: (snapshot: S | null) => void): () => void;
}
/**
 * `within` wraps each delivery. A Svelte package passes `untrack`: an editor reports that it stopped
 * while Svelte removes its block, where a subscriber's write to `$state` is refused unless untracked.
 */
export function readableState<S>(
	store: StateStore<S>,
	within: CallWithin = (call) => call(),
): ReadableState<S> {
	return { subscribe: (run) => followStore(store, (snapshot) => within(() => run(snapshot))) };
}

/**
 * A store that follows whatever handle `current()` returns now (a React ref, an Angular
 * `viewChild`): every call resolves the handle again, so it works before mount and across
 * remounts. Before mount the snapshot is `null` and subscribing is a no-op that the framework
 * repeats once the handle exists.
 */
export function handleState<S>(current: () => unknown): StateStore<S> {
	return {
		subscribe: (onChange) => stateOf<S>(current())?.subscribe(onChange) ?? (() => {}),
		getSnapshot: () => stateOf<S>(current())?.getSnapshot() ?? null,
	};
}

/** Reactive state of one element, for code that already holds it (a Svelte action, vanilla). */
export interface ElementState<S> extends ReadableState<S> {
	/** The current snapshot (a getter; wrap it in `$state` or `fromStore` for runes). */
	readonly current: S | null;
	getSnapshot(): S | null;
	/** The plain store, for `useSyncExternalStore` or `followStore`. */
	readonly store: StateStore<S>;
	dispose(): void;
}

/** Follows `element` through `spec` until `dispose`. */
export function createElementState<E, S>(element: E, spec: StateSpec<E, S>): ElementState<S> {
	const store = createStateStore(spec);
	store.attach(element);
	return {
		get current() {
			return store.getSnapshot();
		},
		getSnapshot: store.getSnapshot,
		store: { subscribe: store.subscribe, getSnapshot: store.getSnapshot },
		subscribe: (run) => followStore(store, run),
		dispose: () => store.detach(),
	};
}
