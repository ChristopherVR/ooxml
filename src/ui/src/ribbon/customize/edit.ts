/** The edits of Customize Ribbon. Each takes the layout and returns the next one. */
import type { RibbonCatalog } from './arrange';
import {
	RIBBON_LAYOUT_LIMITS,
	customKey,
	entryOf,
	isCustomTab,
	isLayoutName,
	type RibbonLayout,
} from './layout';
import { viewRibbon, type TabView } from './view';

/** `keys` with `key` swapped with its neighbour `by` places away; unchanged at either end. */
export function moveKey(keys: readonly string[], key: string, by: -1 | 1): string[] {
	const next = [...keys];
	const from = next.indexOf(key);
	const to = from + by;
	if (from < 0 || to < 0 || to >= next.length) return next;
	[next[from], next[to]] = [next[to]!, next[from]!];
	return next;
}

const without = <T>(map: Readonly<Record<string, T>>, keys: ReadonlySet<string>) =>
	Object.fromEntries(Object.entries(map).filter(([key]) => !keys.has(key)));

const keysOf = (items: readonly { readonly key: string }[]) => items.map(({ key }) => key);

export class RibbonLayoutEditor {
	readonly tabs: readonly TabView[];

	constructor(
		private readonly catalog: RibbonCatalog,
		readonly layout: RibbonLayout,
		locale = 'en',
	) {
		this.tabs = viewRibbon(catalog, layout, locale);
	}

	/** The tabs that change place and trade groups. */
	get movableTabs(): readonly TabView[] {
		return this.tabs.filter((tab) => !tab.contextual);
	}

	moveTab(key: string, by: -1 | 1): RibbonLayout {
		return { ...this.layout, tabs: moveKey(keysOf(this.movableTabs), key, by) };
	}

	moveGroup(tab: string, key: string, by: -1 | 1): RibbonLayout {
		return this.#withGroups({ [tab]: moveKey(this.#groupsOf(tab), key, by) });
	}

	/** Puts a group at the end of another tab. */
	moveGroupTo(from: string, key: string, to: string): RibbonLayout {
		if (from === to) return this.layout;
		// An imported layout may name a group on several tabs, so it leaves every list first.
		const lists = Object.entries({ ...this.layout.groups, [from]: this.#groupsOf(from) }).map(
			([tab, groups]) => [tab, groups.filter((group) => group !== key)] as const,
		);
		return this.#withGroups({ ...Object.fromEntries(lists), [to]: [...this.#groupsOf(to), key] });
	}

	moveCommand(group: string, id: string, by: -1 | 1): RibbonLayout {
		return this.#withCommands(group, moveKey(this.#commandsOf(group), id, by));
	}

	addCommand(group: string, id: string): RibbonLayout {
		return this.#withCommands(group, [...new Set([...this.#commandsOf(group), id])]);
	}

	removeCommand(group: string, id: string): RibbonLayout {
		return this.#withCommands(
			group,
			this.#commandsOf(group).filter((candidate) => candidate !== id),
		);
	}

	/** Gives a tab or group a name; an empty one returns the product's. */
	rename(key: string, name: string): RibbonLayout {
		const next = name.replace(/[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]+/gu, ' ').trim();
		const names = without(this.layout.names, new Set([key]));
		const own = this.catalog
			.flatMap((tab) => [tab, ...tab.groups])
			.find((item) => item.key === key)?.label;
		if (!isLayoutName(next)) return own === undefined ? this.layout : { ...this.layout, names };
		return { ...this.layout, names: next === own ? names : { ...names, [key]: next } };
	}

	setTabHidden(key: string, hidden: boolean): RibbonLayout {
		const others = this.layout.hiddenTabs.filter((tab) => tab !== key);
		return { ...this.layout, hiddenTabs: hidden ? [...others, key] : others };
	}

	setCommandHidden(id: string, hidden: boolean): RibbonLayout {
		const others = this.layout.hidden.filter((command) => command !== id);
		return { ...this.layout, hidden: hidden ? [...others, id] : others };
	}

	/** Adds a tab after the others. Undefined when the layout is full. */
	addTab(name: string): { key: string; layout: RibbonLayout } | undefined {
		const key = this.#freeKey('tab');
		return key === undefined
			? undefined
			: {
					key,
					layout: {
						...this.layout,
						tabs: [...keysOf(this.movableTabs), key],
						names: { ...this.layout.names, [key]: name },
					},
				};
	}

	addGroup(tab: string, name: string): { key: string; layout: RibbonLayout } | undefined {
		const key = this.#freeKey('group');
		if (key === undefined) return undefined;
		const layout = this.#withGroups({ [tab]: [...this.#groupsOf(tab), key] });
		return { key, layout: { ...layout, names: { ...layout.names, [key]: name } } };
	}

	removeGroup(tab: string, key: string): RibbonLayout {
		const gone = new Set([key]);
		return {
			...this.#withGroups({ [tab]: this.#groupsOf(tab).filter((group) => group !== key) }),
			names: without(this.layout.names, gone),
			commands: without(this.layout.commands, gone),
		};
	}

	/** Removes a tab the user made: the product's groups on it go home, the user's groups go. */
	removeTab(key: string): RibbonLayout {
		if (!isCustomTab(key)) return this.layout;
		const groups = this.tabs.find((tab) => tab.key === key)?.groups ?? [];
		const gone = new Set([key, ...keysOf(groups.filter((group) => group.custom))]);
		return {
			...this.layout,
			tabs: this.layout.tabs.filter((tab) => tab !== key),
			hiddenTabs: this.layout.hiddenTabs.filter((tab) => tab !== key),
			names: without(this.layout.names, gone),
			groups: without(this.layout.groups, gone),
			commands: without(this.layout.commands, gone),
		};
	}

	#groupsOf(tab: string): string[] {
		return keysOf(this.tabs.find((candidate) => candidate.key === tab)?.groups ?? []);
	}

	#commandsOf(group: string): string[] {
		return this.tabs
			.flatMap((tab) => tab.groups)
			.filter(({ key }) => key === group)
			.flatMap(({ commands }) => commands.map(({ id }) => id));
	}

	/** The lists of the named tabs. The other tabs that hold moved groups have theirs already. */
	#withGroups(groups: Readonly<Record<string, readonly string[]>>): RibbonLayout {
		return { ...this.layout, groups: { ...this.layout.groups, ...groups } };
	}

	#withCommands(group: string, ids: readonly string[]): RibbonLayout {
		return { ...this.layout, commands: { ...this.layout.commands, [group]: ids } };
	}

	#freeKey(kind: 'tab' | 'group'): string | undefined {
		const used = new Set([
			...this.layout.tabs,
			...Object.keys(this.layout.names),
			...Object.values(this.layout.groups).flat(),
		]);
		if (Object.keys(this.layout.names).length >= RIBBON_LAYOUT_LIMITS.entries) return undefined;
		let number = 1;
		while (
			used.has(customKey(kind, number)) ||
			entryOf(this.layout.groups, customKey(kind, number))
		)
			number++;
		return customKey(kind, number);
	}
}
