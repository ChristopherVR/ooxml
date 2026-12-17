// The lifecycle callbacks every product offers under the same names (`onReady`, `onLoad`,
// `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`, `onSelectionChange`), mapped once in
// the contract onto the element events that carry them. A product's own handler names keep working
// alongside; a slot is wired only when the contract maps it.

/** The standard callback names, in documentation order. */
export const LIFECYCLE_SLOTS = [
	'onReady',
	'onLoad',
	'onError',
	'onDirtyChange',
	'onModeChange',
	'onZoomChange',
	'onSelectionChange',
] as const;
export type LifecycleSlot = (typeof LIFECYCLE_SLOTS)[number];

/** One slot: the element event that fires it, and the callback's arguments (default the detail). */
export interface LifecycleRule {
	readonly event: string;
	readonly args?: (event: CustomEvent) => readonly unknown[];
}

/**
 * Slot to event name or rule. `onReady: 'mount'` means the binding itself calls `onReady(handle)`
 * once the element is mounted (the element has no ready event).
 */
export type LifecycleMap = { readonly [K in LifecycleSlot]?: string | LifecycleRule };

interface WithLifecycle {
	readonly events: Readonly<Record<string, { readonly option: string }>>;
	readonly lifecycle?: LifecycleMap;
}

/** The slot rules to listen for: those the contract maps to an event and its events do not
 * already deliver under the same option name. */
export function lifecycleRules(contract: WithLifecycle): [LifecycleSlot, LifecycleRule][] {
	const lifecycle = contract.lifecycle;
	if (!lifecycle) return [];
	const delivered = new Set(Object.values(contract.events).map((rule) => rule.option));
	const rules: [LifecycleSlot, LifecycleRule][] = [];
	for (const slot of LIFECYCLE_SLOTS) {
		const entry = lifecycle[slot];
		if (entry === undefined || entry === 'mount' || delivered.has(slot)) continue;
		rules.push([slot, typeof entry === 'string' ? { event: entry } : entry]);
	}
	return rules;
}

/** The slots a contract adds as handler options (every mapped slot its events do not name). */
export function lifecycleOptionNames(contract: WithLifecycle): LifecycleSlot[] {
	const lifecycle = contract.lifecycle;
	if (!lifecycle) return [];
	const delivered = new Set(Object.values(contract.events).map((rule) => rule.option));
	return LIFECYCLE_SLOTS.filter((slot) => lifecycle[slot] !== undefined && !delivered.has(slot));
}

/** Whether the binding calls `onReady(handle)` itself after mounting. */
export const readyOnMount = (contract: { readonly lifecycle?: LifecycleMap }): boolean =>
	contract.lifecycle?.onReady === 'mount';

/** Vue emit and Angular output name of a slot: `onDirtyChange` is `dirtyChange`. */
export const lifecycleEmitName = (slot: string): string =>
	slot.charAt(2).toLowerCase() + slot.slice(3);
