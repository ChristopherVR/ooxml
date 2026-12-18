// The element wiring every framework adapter repeats, written once: listen to the contract's events
// and call the current handler options, and forward changed props by each prop's policy.
import type { BindingContract, EventRule, PropRule } from './contract';
import { lifecycleRules, type LifecycleMap } from './lifecycle';
import { createPropTracker } from './tracker';

/** Stops some (or, without names, all) of the listeners `listenEvents` added. */
export type Unlisten = (names?: Iterable<string>) => void;

interface Subscription {
	readonly event: string;
	/** The handler option to call. */
	readonly option: string;
	readonly args?: ((event: CustomEvent) => readonly unknown[]) | undefined;
}

/** Calls the handler option of each subscription, read through `handlers()` at event time. */
function listen(
	element: EventTarget,
	subscriptions: readonly Subscription[],
	handlers: () => object,
	onEvent?: (name: string, event: CustomEvent) => void,
): Unlisten {
	let active = subscriptions.map(({ event: name, option, args }) => {
		const listener = (event: Event) => {
			const custom = event as CustomEvent;
			onEvent?.(name, custom);
			const handler = (handlers() as Record<string, unknown>)[option];
			if (typeof handler === 'function')
				(handler as (...values: unknown[]) => void)(...(args?.(custom) ?? [custom.detail]));
		};
		element.addEventListener(name, listener);
		return { name, listener };
	});
	return (names) => {
		const only = names && new Set(names);
		active = active.filter(({ name, listener }) => {
			if (only && !only.has(name)) return true;
			element.removeEventListener(name, listener);
			return false;
		});
	};
}

/**
 * Listens to every event in `events` on `element`; each one calls the handler option the rule
 * names, read through `handlers()` at event time, with the rule's arguments. `onEvent` runs first
 * (a product records what the element emitted, so it is not echoed back as a prop).
 */
export const listenEvents = (
	element: EventTarget,
	events: Readonly<Record<string, EventRule>>,
	handlers: () => object,
	onEvent?: (name: string, event: CustomEvent) => void,
): Unlisten =>
	listen(
		element,
		Object.entries(events).map(([event, { option, args }]) => ({ event, option, args })),
		handlers,
		onEvent,
	);

export interface BoundElement<P> {
	/** Forwards the props whose policy says so (every policy but `manual`). */
	update(next: { readonly [K in keyof P]?: P[K] | undefined }): void;
	/** The value last written for `key`. */
	sent(key: keyof P & string): unknown;
	unlisten: Unlisten;
}

export interface BindElementOptions {
	onEvent?: (name: string, event: CustomEvent) => void;
}

/**
 * Listens to the standard lifecycle slots the contract maps (`onLoad`, `onDirtyChange`...) and
 * calls the handler option of the slot's name. Slots the contract's events already deliver under
 * the same option are skipped, so no callback runs twice.
 */
export const listenLifecycle = (
	element: EventTarget,
	contract: {
		readonly events: Readonly<Record<string, EventRule>>;
		readonly lifecycle?: LifecycleMap;
	},
	handlers: () => object,
): Unlisten =>
	listen(
		element,
		lifecycleRules(contract).map(([option, { event, args }]) => ({ event, option, args })),
		handlers,
	);

/**
 * Wires `element` to a product contract. `handlers()` returns the current handler options (the
 * latest props), read at event time. Product-specific steps (a document model that must follow
 * collaboration, `src` supersession) stay in the product's mount function around `update`.
 */
export function bindElement<E extends EventTarget, P extends object>(
	element: E,
	contract: Pick<BindingContract<E, P>, 'props' | 'events' | 'lifecycle'>,
	handlers: () => object,
	options: BindElementOptions = {},
): BoundElement<P> {
	type Key = keyof P & string;
	const tracker = createPropTracker<Key>();
	const rules = Object.entries(contract.props) as [Key, PropRule<E, unknown>][];
	for (const [key, rule] of rules) if ('initial' in rule) tracker.seed(key, rule.initial);
	const unlistenEvents = listenEvents(element, contract.events, handlers, options.onEvent);
	const unlistenLifecycle = listenLifecycle(element, contract, handlers);
	const unlisten: Unlisten = (names) => {
		const list = names ? [...names] : undefined;
		unlistenEvents(list);
		unlistenLifecycle(list);
	};
	return {
		update(next) {
			const values = next as Record<string, unknown>;
			for (const [key, rule] of rules) {
				if (rule.forward === 'manual') continue;
				const raw = values[key];
				if (rule.forward === 'defined' && raw === undefined) continue;
				const value = raw === undefined && rule.fallback !== undefined ? rule.fallback : raw;
				if (rule.forward !== 'always' && !tracker(key, value, rule.same)) continue;
				if (rule.apply) rule.apply(element, value);
				else (element as unknown as Record<string, unknown>)[key] = value;
			}
		},
		sent: (key) => tracker.sent(key),
		unlisten,
	};
}

const tokens = (value: string | undefined): string[] => value?.split(/\s+/u).filter(Boolean) ?? [];

/** Swaps the classes a binding added (`previous`) for `next`, leaving the element's own classes. */
export function syncClassName(
	element: Element,
	previous: string | undefined,
	next: string | undefined,
): void {
	if (previous === next) return;
	element.classList.remove(...tokens(previous));
	element.classList.add(...tokens(next));
}
