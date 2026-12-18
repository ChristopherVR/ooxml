// Page-wide defaults (theme mode, theme colours, locale) one provider gives every product below it.
// Merging, precedence and the mapping onto a product's props live here; the framework files only
// carry the value through their context. An explicit prop always wins over the provider.
import { shallowEqual } from '../equality';

/**
 * The colour names Word and Excel share; Visio maps them onto its own. A product ignores names it
 * does not use, so product-only names (Excel's `gridLine`) may be given as well.
 */
export interface OfficeThemeColors {
	background?: string | undefined;
	foreground?: string | undefined;
	card?: string | undefined;
	cardForeground?: string | undefined;
	popover?: string | undefined;
	popoverForeground?: string | undefined;
	primary?: string | undefined;
	primaryForeground?: string | undefined;
	primaryInk?: string | undefined;
	secondary?: string | undefined;
	secondaryForeground?: string | undefined;
	muted?: string | undefined;
	mutedForeground?: string | undefined;
	accent?: string | undefined;
	accentForeground?: string | undefined;
	destructive?: string | undefined;
	destructiveForeground?: string | undefined;
	border?: string | undefined;
	input?: string | undefined;
	ring?: string | undefined;
	radius?: string | undefined;
	[name: string]: string | undefined;
}

export interface OfficeDefaults {
	/** `auto` follows the page. */
	readonly theme?: 'light' | 'dark' | 'auto' | undefined;
	/** Merged colour by colour with an outer provider's. */
	readonly themeColors?: OfficeThemeColors | undefined;
	/** A BCP 47 tag (`de`, `zh-CN`). */
	readonly locale?: string | undefined;
}

/** What every hook returns without a provider. */
export const NO_DEFAULTS: OfficeDefaults = Object.freeze({});

/** The key the Vue and Svelte contexts use, the same in every copy of this package. */
export const OFFICE_DEFAULTS_KEY: unique symbol = Symbol.for('ooxml-ui.office-defaults') as never;

const definedOnly = <T extends object>(value: T): Partial<T> =>
	Object.fromEntries(
		Object.entries(value).filter(([, entry]) => entry !== undefined),
	) as Partial<T>;

/** `own` over `outer`: a value that is undefined is inherited, and colours merge one by one. */
export function mergeDefaults(outer: OfficeDefaults, own: OfficeDefaults): OfficeDefaults {
	const merged = { ...outer, ...definedOnly(own) };
	return outer.themeColors && own.themeColors
		? { ...merged, themeColors: { ...outer.themeColors, ...definedOnly(own.themeColors) } }
		: merged;
}

const sameDefaults = (a: OfficeDefaults, b: OfficeDefaults): boolean =>
	a.theme === b.theme && a.locale === b.locale && shallowEqual(a.themeColors, b.themeColors);

/**
 * `mergeDefaults` that returns the previous object while nothing changed by value, so an inline
 * `themeColors={{ ... }}` does not re-render or re-colour every editor below. One per provider.
 */
export function createDefaultsMerger(): typeof mergeDefaults {
	let last: OfficeDefaults | undefined;
	return (outer, own) => {
		const next = mergeDefaults(outer, own);
		if (!last || !sameDefaults(last, next)) last = next;
		return last;
	};
}

/** How one prop of a product takes a default. */
export interface DefaultRule {
	readonly from: keyof OfficeDefaults;
	/**
	 * Passed when there is a provider but neither it nor the host gives a value, so a default that
	 * is removed goes away in the editor too.
	 */
	readonly rest?: unknown;
	/** Translates the shared value to the product's (Visio's colour names). Must be pure. */
	// oxlint-disable-next-line typescript/no-explicit-any -- each rule narrows to its own value.
	readonly map?: (value: any) => unknown;
}
/** Prop name to rule. */
export type DefaultRules = Readonly<Record<string, DefaultRule>>;

/** Word and Excel, whose props carry the shared names and values. */
export const OFFICE_DEFAULT_RULES: DefaultRules = {
	theme: { from: 'theme', rest: 'auto' },
	themeColors: { from: 'themeColors', rest: Object.freeze({}) },
	locale: { from: 'locale', rest: 'en' },
};

/** Mapped objects by rule and source, so an unchanged default maps to the same object. */
const mappedValues = new WeakMap<DefaultRule, WeakMap<object, unknown>>();
function valueOf(rule: DefaultRule, defaults: OfficeDefaults): unknown {
	const value = defaults[rule.from];
	if (value === undefined) return rule.rest;
	if (!rule.map) return value;
	if (typeof value !== 'object') return rule.map(value);
	let known = mappedValues.get(rule);
	if (!known) mappedValues.set(rule, (known = new WeakMap()));
	if (!known.has(value)) known.set(value, rule.map(value));
	return known.get(value);
}

/** `props` with the provider's values for the props the host left undefined. */
export function resolveDefaults<P extends object>(
	props: P,
	defaults: OfficeDefaults,
	rules: DefaultRules = OFFICE_DEFAULT_RULES,
): P {
	if (defaults === NO_DEFAULTS) return props;
	const resolved = { ...props } as Record<string, unknown>;
	for (const [name, rule] of Object.entries(rules))
		if (resolved[name] === undefined) resolved[name] = valueOf(rule, defaults);
	return resolved as P;
}

/**
 * `resolveDefaults` for a props object a framework tracks by reading it (Vue, Solid): the same
 * object, where a prop the host left undefined reads the provider's current value.
 */
export function liveDefaults<P extends object>(
	props: P,
	defaults: () => OfficeDefaults,
	rules: DefaultRules = OFFICE_DEFAULT_RULES,
): P {
	return new Proxy(props, {
		get(target, name, receiver) {
			const value: unknown = Reflect.get(target, name, receiver);
			if (value !== undefined || typeof name !== 'string' || !Object.hasOwn(rules, name))
				return value;
			return valueOf(rules[name]!, defaults());
		},
	});
}

/**
 * One object per framework copy for the whole page: the context a framework's `create` makes, found
 * again by every copy of this package (products built apart may each bring one), so one provider
 * serves them all. `owner` is the framework's own function, so two frameworks or versions on one
 * page never share a context.
 */
export function sharedContext<T>(owner: object, create: () => T): T {
	const page = globalThis as { [key: symbol]: WeakMap<object, unknown> | undefined };
	const known = (page[OFFICE_DEFAULTS_KEY] ??= new WeakMap());
	if (!known.has(owner)) known.set(owner, create());
	return known.get(owner) as T;
}
