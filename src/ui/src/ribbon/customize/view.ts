/** The ribbon as Customize Ribbon lists it: the product's catalogue under the user's layout. */
import {
	arrangeKeys,
	arrangeRibbonKeys,
	hiddenTabsOf,
	type RibbonCatalog,
	type RibbonCatalogCommand,
} from './arrange';
import { customName } from './custom-names';
import { entryOf, isCustomGroup, isCustomTab, type RibbonLayout } from './layout';

export interface GroupView {
	readonly key: string;
	readonly label: string;
	readonly custom: boolean;
	readonly commands: readonly RibbonCatalogCommand[];
}

export interface TabView {
	readonly key: string;
	readonly label: string;
	readonly custom: boolean;
	readonly contextual: boolean;
	readonly hidden: boolean;
	readonly groups: readonly GroupView[];
}

/** Every command of the catalogue that a group the user made can hold, once each. */
export function addableCommands(catalog: RibbonCatalog): RibbonCatalogCommand[] {
	const found = new Map<string, RibbonCatalogCommand>();
	for (const tab of catalog)
		if (!tab.contextual)
			for (const group of tab.groups)
				for (const command of group.commands)
					if (command.addable && !found.has(command.id)) found.set(command.id, command);
	return [...found.values()].sort((a, b) => a.label.localeCompare(b.label));
}

export function viewRibbon(catalog: RibbonCatalog, layout: RibbonLayout, locale = 'en'): TabView[] {
	const tabs = new Map(catalog.map((tab) => [tab.key, tab]));
	const groups = new Map(catalog.flatMap((tab) => tab.groups.map((group) => [group.key, group])));
	const addable = new Map(addableCommands(catalog).map((command) => [command.id, command]));
	const nameOf = (key: string, label: string | undefined) =>
		entryOf(layout.names, key) ?? label ?? customName(key, locale);
	const groupView = (key: string): GroupView => {
		const native = groups.get(key);
		const saved = entryOf(layout.commands, key);
		const own = new Map((native?.commands ?? []).map((command) => [command.id, command]));
		const commands = native
			? arrangeKeys(
					[...own.keys()],
					saved?.filter((id) => own.has(id)),
				).map((id) => own.get(id)!)
			: (saved ?? []).flatMap((id) => addable.get(id) ?? []);
		return { key, label: nameOf(key, native?.label), custom: isCustomGroup(key), commands };
	};
	const arranged = arrangeRibbonKeys(
		catalog.map(({ key, groups: list, contextual }) => ({
			key,
			groups: list.map((group) => group.key),
			...(contextual ? { contextual } : {}),
		})),
		layout,
	);
	const hidden = hiddenTabsOf(
		arranged.map(({ key }) => key).filter((key) => !tabs.get(key)?.contextual),
		layout,
	);
	return arranged.map(({ key, groups: list }) => ({
		key,
		label: nameOf(key, tabs.get(key)?.label),
		custom: isCustomTab(key),
		contextual: tabs.get(key)?.contextual === true,
		hidden: hidden.has(key),
		groups: list.map(groupView),
	}));
}
