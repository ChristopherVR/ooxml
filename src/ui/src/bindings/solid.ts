// `ooxml-ui/bindings/solid`: one Solid component per product, written without JSX so it needs no
// compiler: the component returns its host <div>, re-applies options reactively and hands the
// handle to a ref callback prop (`editorRef`). On the server it renders the empty host, which the
// browser claims while hydrating.
import { createEffect, createSignal, onCleanup, onMount, type Accessor } from 'solid-js';
import { getNextElement, isServer, ssrElement } from 'solid-js/web';
import type { MountedBinding } from './contract';
import { createBindingController, type ControllerContract } from './controller';
import type { DeferredHandleOptions, HandleSpec } from './handle';
import { followStore, stateOf } from './state';

export interface SolidBindingConfig<Props, O, B, H, E = unknown, S = unknown> {
	handle: HandleSpec<H>;
	handleOptions?: DeferredHandleOptions;
	mount(host: HTMLDivElement, options: O): B;
	/** The mount options; reading each prop here is what makes the effect track it. */
	options(props: Props): O;
	/** The callback prop that receives the handle once mounted. Default `editorRef`. */
	ref?: string;
	/** The contract's `state` (for `createBindingState`) and `lifecycle` (`onReady: 'mount'`). */
	contract?: ControllerContract<E, S>;
	/** The element the state follows; default the binding's `element` member. */
	element?: (binding: B) => E;
}

export function createSolidBinding<
	Props extends { class?: string | undefined },
	H,
	O,
	B extends MountedBinding<O> = MountedBinding<O>,
	E = unknown,
	S = unknown,
>(config: SolidBindingConfig<Props, O, B, H, E, S>): (props: Props) => HTMLDivElement {
	const refName = config.ref ?? 'editorRef';
	return function Binding(props: Props): HTMLDivElement {
		if (isServer)
			return ssrElement(
				'div',
				{ class: props.class },
				undefined,
				true,
			) as unknown as HTMLDivElement;
		const host = getNextElement(() => document.createElement('div')) as HTMLDivElement;
		const [binding, setBinding] = createSignal<B>();
		// The handle reads the controller's current binding, so after cleanup its members throw
		// (or read their fallback) instead of reaching a destroyed element.
		const controller = createBindingController<O, H, B, E, S>({
			handle: config.handle,
			mount: config.mount,
			onBinding: (value) => setBinding(() => value),
			...(config.handleOptions ? { handleOptions: config.handleOptions } : {}),
			...(config.contract ? { contract: config.contract } : {}),
			...(config.element ? { element: config.element } : {}),
		});
		onMount(() => {
			controller.mount(host, config.options(props));
			const ref = (props as Record<string, unknown>)[refName];
			if (typeof ref === 'function') ref(controller.handle);
		});
		createEffect(() => {
			const current = binding();
			if (!current) return;
			host.className = props.class ?? '';
			current.update(config.options(props));
		});
		onCleanup(() => controller.destroy());
		return host;
	};
}

/**
 * The element's state through a binding's handle, as a Solid accessor: `null` until the handle
 * arrives and after unmount. Call it in a component or root; the subscription ends with it.
 * Products re-export it typed: `createWordState = (handle) => createBindingState<WordState>(handle)`.
 */
export function createBindingState<S>(handle: Accessor<unknown>): Accessor<S | null> {
	const [state, setState] = createSignal<S | null>(null);
	createEffect(() => {
		const store = stateOf<S>(handle());
		if (!store) return void setState(null);
		onCleanup(followStore(store, (value) => setState(() => value)));
	});
	return state;
}
