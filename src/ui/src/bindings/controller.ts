// The lifecycle of one mounted binding, framework-neutral: mount into a host, forward options,
// tear down, and keep the handle and the state store that outlive each mount. The React, Vue and
// Solid factories run on it; vanilla, Angular and Svelte adapters call it directly.
import type { MountedBinding } from './contract';
import { deferredHandle, type DeferredHandleOptions, type HandleSpec } from './handle';
import { readyOnMount, type LifecycleMap } from './lifecycle';
import { attachState, createStateStore, type StateSpec, type StateStore } from './state';

/** The parts of a contract the controller reads: the reactive state and `onReady: 'mount'`. */
export interface ControllerContract<E, S> {
	readonly state?: StateSpec<E, S>;
	readonly lifecycle?: LifecycleMap;
}

export interface BindingControllerConfig<O, B, H, E = unknown, S = unknown> {
	handle: HandleSpec<H>;
	handleOptions?: DeferredHandleOptions;
	/** Creates the element inside `host`; the binding it returns also serves the handle. */
	mount(host: HTMLElement, options: O): B;
	/** Supplies `state` and `lifecycle`; without `state` the store's snapshot stays `null`. */
	contract?: ControllerContract<E, S>;
	/** The element the state follows; default the binding's `element` member. */
	element?: (binding: B) => E;
	/** Called with the binding after mount and `undefined` before teardown (a Vue `shallowRef`). */
	onBinding?: (binding: B | undefined) => void;
	/**
	 * Where the handle reads the mounted binding; default the controller's own. A Vue factory
	 * reads its `shallowRef` here so computeds over handle members follow mount and unmount.
	 */
	current?: () => B | undefined;
}

export interface BindingController<O, B, H, S = unknown> {
	/** One handle for the controller's whole life; it carries the state store (`stateOf`). */
	readonly handle: H;
	/** The element's snapshot while mounted, `null` otherwise; subscribers survive remounts. */
	readonly state: StateStore<S>;
	/** The mounted binding, or `undefined`. */
	readonly binding: B | undefined;
	/** Mounts (tearing down a previous mount first) and calls `onReady(handle)` when declared. */
	mount(host: HTMLElement, options: O): B;
	/** Forwards options to the mounted binding; ignored while unmounted. */
	update(options: O): void;
	/** Unmounts; safe to call twice, and `mount` may run again (React StrictMode). */
	destroy(): void;
}

const bindingElement = (binding: unknown): unknown => {
	try {
		return (binding as { element?: unknown }).element;
	} catch {
		return undefined;
	}
};

export function createBindingController<
	O,
	H,
	B extends MountedBinding<O> = MountedBinding<O>,
	E = unknown,
	S = unknown,
>(config: BindingControllerConfig<O, B, H, E, S>): BindingController<O, B, H, S> {
	let binding: B | undefined;
	const spec = config.contract?.state;
	const store = spec ? createStateStore(spec) : undefined;
	const state: StateStore<S> = store ?? { subscribe: () => () => {}, getSnapshot: () => null };
	const handle = attachState(
		deferredHandle(
			config.handle,
			(config.current ?? (() => binding)) as unknown as () => H | undefined,
			config.handleOptions,
		) as object,
		state,
	) as H;
	const elementOf = config.element ?? (bindingElement as (binding: B) => E);
	const controller: BindingController<O, B, H, S> = {
		handle,
		state,
		get binding() {
			return binding;
		},
		mount(host, options) {
			controller.destroy();
			const mounted = config.mount(host, options);
			binding = mounted;
			config.onBinding?.(mounted);
			const element = elementOf(mounted);
			if (store && element) store.attach(element);
			if (config.contract && readyOnMount(config.contract)) {
				const onReady = (options as { onReady?: unknown } | undefined)?.onReady;
				if (typeof onReady === 'function') (onReady as (handle: H) => void)(handle);
			}
			return mounted;
		},
		update(options) {
			binding?.update(options);
		},
		destroy() {
			const mounted = binding;
			if (!mounted) return;
			binding = undefined;
			config.onBinding?.(undefined);
			store?.detach();
			mounted.destroy();
		},
	};
	return controller;
}
