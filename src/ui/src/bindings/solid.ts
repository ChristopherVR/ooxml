// `ooxml-ui/bindings/solid`: one Solid component per product, written without JSX so it needs no
// compiler: the component returns its host <div>, re-applies options reactively and hands the
// handle to a ref callback prop (`editorRef`). On the server it renders the empty host, which the
// browser claims while hydrating.
import { createEffect, createSignal, onCleanup, onMount, type Accessor } from 'solid-js';
import { escape, getNextElement, isServer, ssr, ssrHydrationKey, ssrStyle } from 'solid-js/web';
import type { MountedBinding } from './contract';
import { createBindingController, type ControllerContract } from './controller';
import type { DeferredHandleOptions, HandleSpec } from './handle';
import { followStore, stateOf } from './state';

/** Inline style for the host, Solid's `style` prop shape: kebab-case properties. */
export type SolidHostStyle = Record<string, string | number | undefined>;

/** Host attributes beyond `class` that the component owns, on the server and in the browser. */
export interface SolidHostAttributes {
	style?: SolidHostStyle | undefined;
	/** Plain attributes such as `aria-label`; `undefined` leaves the attribute out. */
	attributes?: Record<string, string | undefined> | undefined;
}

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
	/**
	 * Host attributes read from the props: rendered (escaped) on the server and kept in step in
	 * the browser, where a style property or attribute that is dropped is removed.
	 */
	host?: (props: Props) => SolidHostAttributes;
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
		if (isServer) return serverHost(props.class, config.host?.(props));
		const host = getNextElement(() => document.createElement('div')) as HTMLDivElement;
		if (config.host) {
			const read = config.host;
			let previous: SolidHostAttributes = {};
			createEffect(() => {
				const next = read(props);
				applyHostAttributes(host, next, previous);
				previous = next;
			});
		}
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

// The attribute names a host may carry; anything else is skipped rather than written unescaped.
const ATTRIBUTE_NAME = /^[a-z][a-z0-9-]*$/i;

/**
 * The empty host as server markup, with its hydration key. Written by hand rather than with
 * `ssrElement`, which leaves a trailing space in `class` and renders `class=""` when unset.
 */
function serverHost(className: string | undefined, host: SolidHostAttributes | undefined) {
	// `escape(value, true)` is Solid's attribute escaping; its declaration omits the flag.
	const quote = escape as (value: string, attribute: boolean) => string;
	let attributes = className ? ` class="${quote(className, true)}"` : '';
	const style = host?.style ? ssrStyle(host.style as Record<string, string>) : '';
	if (style) attributes += ` style="${style}"`;
	for (const [name, value] of Object.entries(host?.attributes ?? {}))
		if (value !== undefined && ATTRIBUTE_NAME.test(name))
			attributes += ` ${name}="${quote(value, true)}"`;
	return ssr(['<div', '', '></div>'], ssrHydrationKey(), attributes) as unknown as HTMLDivElement;
}

/** Applies `next` to the host, removing what `previous` set and `next` drops. */
function applyHostAttributes(
	host: HTMLElement,
	next: SolidHostAttributes,
	previous: SolidHostAttributes,
): void {
	const style = next.style ?? {};
	for (const name of Object.keys(previous.style ?? {}))
		if (style[name] === undefined) host.style.removeProperty(name);
	for (const [name, value] of Object.entries(style))
		if (value === undefined) host.style.removeProperty(name);
		else host.style.setProperty(name, String(value));
	const attributes = next.attributes ?? {};
	for (const name of Object.keys(previous.attributes ?? {}))
		if (attributes[name] === undefined) host.removeAttribute(name);
	for (const [name, value] of Object.entries(attributes)) {
		if (!ATTRIBUTE_NAME.test(name)) continue;
		if (value === undefined) host.removeAttribute(name);
		else host.setAttribute(name, value);
	}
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
