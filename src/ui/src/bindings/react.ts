// `ooxml-ui/bindings/react`: one React component per product, generated from its mount function.
// React owns the host <div> and the lifecycle; the element owns all document behaviour.
import {
	createElement,
	forwardRef,
	useEffect,
	useImperativeHandle,
	useLayoutEffect,
	useMemo,
	useRef,
	useState,
	useSyncExternalStore,
	type ForwardRefExoticComponent,
	type PropsWithoutRef,
	type RefAttributes,
	type RefObject,
} from 'react';
import type { MountedBinding } from './contract';
import { createBindingController, type ControllerContract } from './controller';
import type { DeferredHandleOptions, HandleSpec } from './handle';
import { stateOf, type StateStore } from './state';

export interface ReactBindingConfig<Props, O, B, H, E = unknown, S = unknown> {
	displayName: string;
	/** The members the component's `ref` exposes. */
	handle: HandleSpec<H>;
	handleOptions?: DeferredHandleOptions;
	/** Creates the element inside `host`; the binding it returns also serves the handle. */
	mount(host: HTMLDivElement, options: O): B;
	/** The mount options for a render's props; default the props themselves. */
	options?: (props: Props) => O;
	/** Attributes of the host `<div>`; default `{ className: props.className }`. */
	host?: (props: Props) => Record<string, unknown>;
	/** The contract's `state` (for `useBindingState`) and `lifecycle` (`onReady: 'mount'`). */
	contract?: ControllerContract<E, S>;
	/** The element the state follows; default the binding's `element` member. */
	element?: (binding: B) => E;
}

const defaultHost = (props: object) => ({
	className: (props as { className?: string }).className,
});

/**
 * A `forwardRef` component that mounts once, forwards every render's props through
 * `binding.update` (the binding itself skips unchanged values) and exposes a handle that throws a
 * clear error before mount. The handle also carries the state store `useBindingState` reads.
 */
export function createReactBinding<
	Props extends object,
	H,
	O = Props,
	B extends MountedBinding<O> = MountedBinding<O>,
	E = unknown,
	S = unknown,
>(
	config: ReactBindingConfig<Props, O, B, H, E, S>,
): ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>> {
	const toOptions = config.options ?? ((props: Props) => props as unknown as O);
	const hostProps = config.host ?? defaultHost;
	const component = forwardRef<H, Props>(function Binding(props, ref) {
		const host = useRef<HTMLDivElement>(null);
		const latest = useRef(props);
		latest.current = props;
		// Created once per instance and free of side effects, so StrictMode's double render and
		// double mount (mount, destroy, mount) reuse one handle and one state store.
		const [controller] = useState(() =>
			createBindingController<O, H, B, E, S>({
				handle: config.handle,
				mount: config.mount,
				...(config.handleOptions ? { handleOptions: config.handleOptions } : {}),
				...(config.contract ? { contract: config.contract } : {}),
				...(config.element ? { element: config.element } : {}),
			}),
		);
		useEffect(() => {
			controller.mount(host.current!, toOptions(latest.current as Props));
			return () => controller.destroy();
		}, []);
		useEffect(() => {
			controller.update(toOptions(props as Props));
		}, [props]);
		useImperativeHandle(ref, () => controller.handle, []);
		return createElement('div', { ref: host, ...hostProps(props as Props) });
	});
	component.displayName = config.displayName;
	return component;
}

/**
 * The element's state snapshot through a component's ref (`useSyncExternalStore`): `null` before
 * mount and after unmount, the same object while nothing changed. Products re-export it typed:
 * `export const useWordState = (ref) => useBindingState<WordState>(ref)`.
 */
export function useBindingState<S>(ref: RefObject<unknown>): S | null {
	// The ref fills during commit, after this render, so a layout effect picks up the handle it
	// holds (mount, replacement, unmount) and re-renders before paint when it changed. The store
	// is memoised on that handle: re-renders keep one subscription.
	const [target, setTarget] = useState<unknown>(null);
	useLayoutEffect(() => {
		const current = ref.current ?? null;
		if (current !== target) setTarget(() => current);
	});
	const store = useMemo<StateStore<S>>(
		() => stateOf<S>(target) ?? { subscribe: () => () => {}, getSnapshot: () => null },
		[target],
	);
	return useSyncExternalStore(store.subscribe, store.getSnapshot, () => null);
}
