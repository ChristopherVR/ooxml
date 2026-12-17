// Reactive element state for every framework: a contract's `state` spec reads a snapshot from the
// element and names what invalidates it; a store turns that into `subscribe` / `getSnapshot`,
// which React's `useSyncExternalStore`, a Vue `shallowRef`, a Solid signal, an Angular signal and
// a Svelte store or rune all consume the same way.
import { shallowEqual, type Equality } from './equality';

/** How a binding reads its element's state, declared once in the product's contract. */
export interface StateSpec<E = never, S = unknown> {
	/** The current snapshot. Called after each invalidating event and on every `getSnapshot`. */
	read(element: E): S;
	/** Element events after which the snapshot may have changed (`dirty-change`, `zoom-change`). */
	readonly events?: readonly string[];
	/** Another change source (a controller's own `subscribe`); returns its unsubscribe. */
	subscribe?(element: E, onChange: () => void): () => void;
	/**
	 * When two snapshots count as the same, so an unchanged state keeps its identity. Default
	 * `shallowEqual` for objects and `Object.is` otherwise. A method, not a function property, so a
	 * spec for a narrower element or state still passes where `StateSpec<unknown>` is expected.
	 */
	same?(a: S, b: S): boolean;
}

/** `subscribe` / `getSnapshot`: the shape `useSyncExternalStore` takes. `null` while unmounted. */
export interface StateStore<S> {
	subscribe(onChange: () => void): () => void;
	getSnapshot(): S | null;
}

/** A store a binding owns for its whole life: subscribers survive mount, unmount and remount. */
export interface ElementStateStore<E, S> extends StateStore<S> {
	/** Follows `element` (replacing any previous one) and notifies when the snapshot changed. */
	attach(element: E): void;
	/** Stops following; the snapshot becomes `null`. */
	detach(): void;
}

const defaultSame = (a: unknown, b: unknown): boolean =>
	Object.is(a, b) ||
	(typeof a === 'object' &&
		typeof b === 'object' &&
		a !== null &&
		b !== null &&
		shallowEqual(a, b));

/** Creates the store a component, controller or action keeps for one mounted element. */
export function createStateStore<E, S>(spec: StateSpec<E, S>): ElementStateStore<E, S> {
	const same = (spec.same ?? defaultSame) as Equality<S>;
	const listeners = new Set<() => void>();
	let element: E | undefined;
	let attached = false;
	let cached: { value: S } | undefined;
	let notified: S | null = null;
	let stop: (() => void) | undefined;

	const getSnapshot = (): S | null => {
		if (!attached) return null;
		const fresh = spec.read(element as E);
		if (!cached || !same(cached.value, fresh)) cached = { value: fresh };
		return cached.value;
	};
	const notify = () => {
		const current = getSnapshot();
		if (Object.is(current, notified)) return;
		notified = current;
		for (const listener of [...listeners]) listener();
	};
	const detach = () => {
		stop?.();
		stop = undefined;
		attached = false;
		element = undefined;
		cached = undefined;
		notify();
	};
	return {
		subscribe(onChange) {
			listeners.add(onChange);
			return () => void listeners.delete(onChange);
		},
		getSnapshot,
		attach(next) {
			if (attached) detach();
			element = next;
			attached = true;
			const target = next as unknown as EventTarget;
			const names = spec.events ?? [];
			for (const name of names) target.addEventListener(name, notify);
			const external = spec.subscribe?.(next, notify);
			stop = () => {
				for (const name of names) target.removeEventListener(name, notify);
				external?.();
			};
			notify();
		},
		detach() {
			if (attached) detach();
		},
	};
}

/**
 * Mirrors a store into a framework's own reactive cell (an Angular `signal`'s `set`, a Svelte
 * `$state` assignment, a Solid setter): writes the snapshot now and after every change. Returns
 * the unsubscribe.
 */
export function followStore<S>(
	store: StateStore<S>,
	set: (snapshot: S | null) => void,
): () => void {
	set(store.getSnapshot());
	return store.subscribe(() => set(store.getSnapshot()));
}

/** A Svelte store over a state store: `$state` in a component, `fromStore(...)` in runes. */
export interface ReadableState<S> {
	subscribe(run: (snapshot: S | null) => void): () => void;
}
export function readableState<S>(store: StateStore<S>): ReadableState<S> {
	return { subscribe: (run) => followStore(store, run) };
}

/** The key under which a component's handle carries its state store (see `stateOf`). */
export const BINDING_STATE: unique symbol = Symbol.for('ooxml-ui.binding-state') as never;

/** Puts `store` on a handle, not enumerable, so hooks given only the handle or a ref find it. */
export function attachState<H extends object, S>(handle: H, store: StateStore<S>): H {
	Object.defineProperty(handle, BINDING_STATE, { value: store, configurable: true });
	return handle;
}

/** The state store a binding's handle carries, or `undefined` (no `state` in the contract). */
export function stateOf<S>(handle: unknown): StateStore<S> | undefined {
	if (handle === null || (typeof handle !== 'object' && typeof handle !== 'function')) return;
	try {
		return (handle as { [BINDING_STATE]?: StateStore<S> })[BINDING_STATE];
	} catch {
		return undefined;
	}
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
