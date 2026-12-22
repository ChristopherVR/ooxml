/** Lays a product's ribbon out as the user arranged it. Works on keys only; a product draws it. */
import { entryOf, isCustomGroup, isCustomTab, type RibbonLayout } from './layout';

export interface RibbonCatalogCommand {
	readonly id: string;
	readonly label: string;
	/** Commands drawn together with this one (a button and its menu); they move as one. */
	readonly parts?: readonly { readonly id: string; readonly label: string }[];
	/** Whether a group the user made can hold it: plain buttons only. */
	readonly addable?: boolean;
}

export interface RibbonCatalogGroup {
	readonly key: string;
	readonly label: string;
	readonly commands: readonly RibbonCatalogCommand[];
}

/** A tab of the product's own ribbon, in the product's order and the current language. */
export interface RibbonCatalogTab {
	readonly key: string;
	readonly label: string;
	readonly groups: readonly RibbonCatalogGroup[];
	/** Shown for a matching selection only: it keeps its place and its groups. */
	readonly contextual?: boolean;
}

export type RibbonCatalog = readonly RibbonCatalogTab[];

/**
 * The defaults with the listed ones in the saved order, in the slots the listed ones take. A key
 * the defaults do not have goes after the one it follows in the saved list. Keys the list does not
 * name keep their slot, so what a later release adds shows where the product puts it.
 */
export function arrangeKeys(
	defaults: readonly string[],
	saved: readonly string[] | undefined,
): string[] {
	if (!saved?.length) return [...defaults];
	const own = new Set(defaults);
	const listed = saved.filter((key) => own.has(key));
	const isListed = new Set(listed);
	let slot = 0;
	const result = defaults.map((key) => (isListed.has(key) ? listed[slot++]! : key));
	let previous: string | undefined;
	for (const key of saved) {
		if (!own.has(key))
			result.splice(previous === undefined ? 0 : result.indexOf(previous) + 1, 0, key);
		previous = key;
	}
	return result;
}

/** The keys of one tab: its groups and, by group, the commands the user ordered or added. */
export interface ArrangedTab {
	readonly key: string;
	readonly groups: readonly string[];
}

export interface RibbonKeys {
	readonly key: string;
	readonly groups: readonly string[];
	readonly contextual?: boolean;
}

/**
 * The hidden tabs among `order`, the tabs the host left. A ribbon keeps one tab: when all are
 * hidden, the first shows.
 */
export function hiddenTabsOf(order: readonly string[], layout: RibbonLayout): Set<string> {
	const hidden = new Set(layout.hiddenTabs.filter((key) => order.includes(key)));
	if (order[0] !== undefined && hidden.size === order.length) hidden.delete(order[0]);
	return hidden;
}

/** Which groups each tab holds, in order. Each group is in one place; the first tab that asks wins. */
export function arrangeRibbonKeys(
	native: readonly RibbonKeys[],
	layout: RibbonLayout,
): ArrangedTab[] {
	const movable = new Map<string, string>();
	for (const tab of native)
		if (!tab.contextual) for (const group of tab.groups) movable.set(group, tab.key);
	const fixed = native.filter((tab) => tab.contextual).map((tab) => tab.key);
	const order = arrangeKeys(
		native.filter((tab) => !tab.contextual).map((tab) => tab.key),
		layout.tabs.filter(
			(key) => isCustomTab(key) || native.some((tab) => tab.key === key && !tab.contextual),
		),
	);
	const claimed = new Map<string, string>();
	for (const tab of order)
		for (const group of entryOf(layout.groups, tab) ?? [])
			if ((isCustomGroup(group) || movable.has(group)) && !claimed.has(group))
				claimed.set(group, tab);
	return [...order, ...fixed].map((key) => {
		const tab = native.find((candidate) => candidate.key === key);
		const isFixed = tab?.contextual === true;
		const own = (tab?.groups ?? []).filter(
			(group) => isFixed || (claimed.get(group) ?? key) === key,
		);
		const saved = (entryOf(layout.groups, key) ?? []).filter((group) =>
			isFixed ? own.includes(group) : claimed.get(group) === key,
		);
		return { key, groups: arrangeKeys(own, saved) };
	});
}
