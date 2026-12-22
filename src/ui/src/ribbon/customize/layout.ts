/**
 * What a user changed with Customize Ribbon, for every product: plain data that names tabs, groups
 * and commands by keys that no language or release changes. It holds only what differs from the
 * product's own ribbon, so an empty layout is that ribbon.
 */
export interface RibbonLayout {
	/** Commands the user hid. */
	readonly hidden: readonly string[];
	/** Tabs the user hid. */
	readonly hiddenTabs: readonly string[];
	/** Tab keys in the user's order, the tabs they made included. */
	readonly tabs: readonly string[];
	/** Names of the tabs and groups the user made or renamed, by key. */
	readonly names: Readonly<Record<string, string>>;
	/** Group keys by tab, in the user's order; a group may come from another tab. */
	readonly groups: Readonly<Record<string, readonly string[]>>;
	/** Command ids by group, in the user's order. */
	readonly commands: Readonly<Record<string, readonly string[]>>;
}

export const EMPTY_RIBBON_LAYOUT: RibbonLayout = {
	hidden: [],
	hiddenTabs: [],
	tabs: [],
	names: {},
	groups: {},
	commands: {},
};

/** The limits of a layout, stored or imported. */
export const RIBBON_LAYOUT_LIMITS = { entries: 2000, key: 200, name: 64 } as const;

const CUSTOM_TAB = 'custom-tab-';
const CUSTOM_GROUP = 'custom-group-';
export const isCustomTab = (key: string): boolean => /^custom-tab-\d+$/.test(key);
export const isCustomGroup = (key: string): boolean => /^custom-group-\d+$/.test(key);
export const customKey = (kind: 'tab' | 'group', number: number): string =>
	`${kind === 'tab' ? CUSTOM_TAB : CUSTOM_GROUP}${number}`;

const RESERVED = new Set(['__proto__', 'constructor', 'prototype']);
/** Control and format characters, and line breaks. */
const UNSEEN = /[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u;
/** A key of the product or of the user. The user's have one form, since the ribbon makes them. */
export const isLayoutKey = (value: unknown): value is string =>
	typeof value === 'string' &&
	value.length > 0 &&
	value.length < RIBBON_LAYOUT_LIMITS.key &&
	!RESERVED.has(value) &&
	!UNSEEN.test(value) &&
	(!/^custom-(?:tab|group)-/.test(value) || isCustomTab(value) || isCustomGroup(value));

/** A tab or group name: one line of text without control characters. */
export const isLayoutName = (value: unknown): value is string =>
	typeof value === 'string' &&
	value.trim() === value &&
	value.length > 0 &&
	value.length <= RIBBON_LAYOUT_LIMITS.name &&
	!UNSEEN.test(value);

/** The entry of a layout map, never something the object inherits. */
export const entryOf = <T>(map: Readonly<Record<string, T>>, key: string): T | undefined =>
	Object.hasOwn(map, key) ? map[key] : undefined;

const keys = (value: unknown): string[] =>
	Array.isArray(value)
		? [...new Set(value.filter(isLayoutKey))].slice(0, RIBBON_LAYOUT_LIMITS.entries)
		: [];

function map<T>(value: unknown, read: (entry: unknown) => T | undefined): Record<string, T> {
	if (!value || typeof value !== 'object' || Array.isArray(value)) return {};
	return Object.fromEntries(
		Object.entries(value)
			.slice(0, RIBBON_LAYOUT_LIMITS.entries)
			.flatMap(([key, entry]) => {
				const next = isLayoutKey(key) ? read(entry) : undefined;
				return next === undefined ? [] : [[key, next]];
			}),
	);
}

/** Reads a stored layout and drops what is malformed; layouts of earlier versions have fewer parts. */
export function normalizeRibbonLayout(value: unknown): RibbonLayout {
	if (!value || typeof value !== 'object') return EMPTY_RIBBON_LAYOUT;
	const raw = value as Record<string, unknown>;
	return {
		hidden: keys(raw.hidden),
		hiddenTabs: keys(raw.hiddenTabs),
		tabs: keys(raw.tabs),
		names: map(raw.names, (name) => (isLayoutName(name) ? name : undefined)),
		groups: map(raw.groups, keys),
		commands: map(raw.commands, keys),
	};
}

/** Whether the layout changes nothing. */
export const isEmptyRibbonLayout = (layout: RibbonLayout): boolean =>
	Object.values(layout).every((part) => Object.keys(part as object).length === 0);
