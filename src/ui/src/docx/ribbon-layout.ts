import { inHostHiddenTab } from '../embedding/host-ribbon-tabs';
import { localPreference } from '../dialog/local-preference';
import {
	arrangeKeys,
	arrangeRibbonKeys,
	type ArrangedTab,
	type RibbonCatalog,
	type RibbonCatalogCommand,
	type RibbonKeys,
} from '../ribbon/customize/arrange';
import {
	entryOf,
	isCustomGroup,
	isEmptyRibbonLayout,
	normalizeRibbonLayout,
	type RibbonLayout,
} from '../ribbon/customize/layout';
import { customName } from '../ribbon/customize/custom-names';
import {
	applyTabPanels,
	layoutPanels,
	ownPanels,
	ownText,
	placeInOrder,
	rename,
} from '../ribbon/customize/tab-panels';
import { localeOf, translateTemplate } from './localization';
import { fillCustomGroup, isPlainCommand } from './ribbon-custom-group';
import { closeRibbonOverflow, refitRibbon } from './ribbon-overflow';
import { group as createGroup } from './ribbon-parts';
import { ribbonControlId } from './ribbon-visibility';

export {
	EMPTY_RIBBON_LAYOUT,
	normalizeRibbonLayout,
	type RibbonLayout,
} from '../ribbon/customize/layout';

/**
 * The localStorage key of the user's own Customize Ribbon layout. Its keys are stable: a tab by its
 * key (`home`), a group by `<tab>:<English group name>`, the tab being the one Word has it on, and
 * a command by its action id, so a locale change or a new release keeps the layout.
 */
export const RIBBON_LAYOUT_KEY = 'ooxml.docx.ribbonLayout';

const preference = localPreference(RIBBON_LAYOUT_KEY, normalizeRibbonLayout);
export const readRibbonLayout = preference.get;
export const writeRibbonLayout = preference.set;

const GROUP_ORDER = 'dveGroupOrder';
const COMMAND_ORDER = 'dveCommandOrder';
/** The tab Word has a group on, once the group may be elsewhere. */
const HOME_TAB = 'dveHomeTab';
/** Controls whose action id names a command, as Customize Ribbon lists them. */
export const LISTED_CONTROLS =
	'button[aria-label]:not(.ribbon-launcher):not(.ribbon-overflow-button):not(.style-tile), select[aria-label], input[aria-label]';
/** Wrappers that carry one command made of several elements; they move as one. */
const COMPOUND =
	'.ribbon-split, .ribbon-command-split, .ribbon-split-inline, .ribbon-menu, .ribbon-combo, .ribbon-spinner';

/** Tabs of the selection, and those the host removed, keep their groups to themselves. */
const isFixedPanel = (panel: HTMLElement) =>
	'contextual' in panel.dataset || inHostHiddenTab(panel);

const homeOf = (group: HTMLElement): string =>
	group.dataset[HOME_TAB] ?? group.parentElement?.dataset.ribbonTab ?? '';

/** The key of a group: `<home tab>:<English name>`, or the key of one the user made. */
export const groupKey = (group: HTMLElement): string =>
	group.dataset.customGroup ?? `${homeOf(group)}:${group.dataset.label ?? ''}`;

/** The groups of a tab, in their current order. */
export const groupsOf = (panel: HTMLElement): HTMLElement[] => [
	...panel.querySelectorAll<HTMLElement>(':scope > .ribbon-group'),
];

/** The id of each command control in `root`, with the control. */
function commandControls(root: HTMLElement): Array<{ id: string; control: HTMLElement }> {
	const inside = [...root.querySelectorAll<HTMLElement>(LISTED_CONTROLS)];
	return (root.matches(LISTED_CONTROLS) ? [root, ...inside] : inside).flatMap((control) => {
		const id = ribbonControlId(control);
		return id ? [{ id, control }] : [];
	});
}

/**
 * The movable pieces of a group: each command, or the wrapper that draws it with its caret or
 * menu, keyed by its first command's id. A move swaps two pieces, so every row and stack keeps
 * as many pieces as it had and the group's shape stays Word's.
 */
export function commandUnits(group: HTMLElement): Array<{ id: string; unit: HTMLElement }> {
	const units: Array<{ id: string; unit: HTMLElement }> = [];
	const seen = new Set<HTMLElement>();
	for (const { id, control } of commandControls(group)) {
		let unit = control.closest<HTMLElement>(COMPOUND) ?? control;
		if (!group.contains(unit) || unit === group) unit = control;
		if (seen.has(unit)) continue;
		seen.add(unit);
		units.push({ id, unit });
	}
	return units;
}

/** Gives each element its default position once, so a reset can put it back. */
function stamp(elements: readonly HTMLElement[], key: string): void {
	elements.forEach((element, index) => {
		if (element.dataset[key] !== undefined) return;
		// An element added after the first pass (the Styles group) sits just before its neighbour.
		const next = elements.slice(index + 1).find((item) => item.dataset[key] !== undefined);
		const previous = elements
			.slice(0, index)
			.reverse()
			.find((item) => item.dataset[key] !== undefined);
		const value = next
			? Number(next.dataset[key]) - 0.001
			: previous
				? Number(previous.dataset[key]) + 1
				: index;
		element.dataset[key] = String(value);
	});
}

/** The groups Word puts on each tab, wherever the user has them, in Word's order. */
function ownGroups(panels: readonly HTMLElement[], toolbar: HTMLElement) {
	const homes = new Map<string, HTMLElement[]>(
		panels.map((panel) => [panel.dataset.ribbonTab ?? '', []]),
	);
	const groups = layoutPanels(toolbar)
		.flatMap(groupsOf)
		.filter((group) => !group.dataset.customGroup);
	for (const group of groups) homes.get(homeOf(group))?.push(group);
	return homes;
}

const byStamp = (key: string) => (a: HTMLElement, b: HTMLElement) =>
	Number(a.dataset[key] ?? 0) - Number(b.dataset[key] ?? 0);

/** Notes where Word has every group and command, the first time the layout may move them. */
function stampHomes(toolbar: HTMLElement): void {
	for (const [tab, groups] of ownGroups(ownPanels(toolbar), toolbar)) {
		stamp(groups, GROUP_ORDER);
		for (const group of groups) {
			group.dataset[HOME_TAB] = tab;
			stamp(
				commandUnits(group).map(({ unit }) => unit),
				COMMAND_ORDER,
			);
		}
	}
}

/** Puts `order` into the places `current` takes in the tree, wherever those places are. */
function place(current: readonly HTMLElement[], order: readonly HTMLElement[]): void {
	if (current.every((element, index) => element === order[index])) return;
	const marks = current.map((element) => {
		const mark = element.ownerDocument.createComment('');
		element.replaceWith(mark);
		return mark;
	});
	marks.forEach((mark, index) => mark.replaceWith(order[index]!));
}

function arrangeCommands(group: HTMLElement, saved: readonly string[] | undefined): void {
	const units = commandUnits(group);
	const byId = new Map(units.map(({ id, unit }) => [id, unit]));
	const own = [...units].sort((a, b) => byStamp(COMMAND_ORDER)(a.unit, b.unit)).map(({ id }) => id);
	place(
		units.map(({ unit }) => unit),
		arrangeKeys(
			own,
			saved?.filter((id) => byId.has(id)),
		).map((id) => byId.get(id)!),
	);
}

function nameGroup(group: HTMLElement, name: string | undefined): void {
	rename(group, group.dataset.caption ?? group.dataset.label ?? '', name, (caption) => {
		group.dataset.caption = caption;
		group.setAttribute(
			'aria-label',
			translateTemplate(localeOf(group), 'ribbon.groupControls', { group: caption }),
		);
	});
}

function createTab(key: string, locale: string): HTMLElement {
	const panel = document.createElement('div');
	panel.className = 'ribbon-panel';
	panel.id = `dve-panel-${key}`;
	panel.dataset.ribbonTab = key;
	panel.dataset.label = customName(key, locale);
	panel.tabIndex = 0;
	return panel;
}

/** The groups the user made, by key: kept, named and created as the layout says. */
function customGroups(
	toolbar: HTMLElement,
	layout: RibbonLayout,
	arranged: readonly ArrangedTab[],
): Map<string, HTMLElement> {
	const drawn = new Map(
		[...toolbar.querySelectorAll<HTMLElement>('[data-custom-group]')].map((group) => [
			group.dataset.customGroup!,
			group,
		]),
	);
	const wanted = new Map<string, HTMLElement>();
	for (const key of arranged.flatMap((tab) => tab.groups).filter(isCustomGroup)) {
		const name = entryOf(layout.names, key) ?? customName(key, localeOf(toolbar));
		const group = drawn.get(key) ?? createGroup(name);
		group.dataset.customGroup = key;
		group.dataset.label = name;
		nameGroup(group, name);
		wanted.set(key, group);
	}
	for (const [key, group] of drawn) if (!wanted.has(key)) group.remove();
	return wanted;
}

const arrangedRibbons = new WeakSet<HTMLElement>();

/** Arranges every tab, group and command as `layout` says (Word's own ribbon when empty). */
export function applyRibbonOrder(toolbar: HTMLElement, layout: RibbonLayout): void {
	if (isEmptyRibbonLayout(layout) && !arrangedRibbons.has(toolbar)) return;
	arrangedRibbons.add(toolbar);
	const panels = ownPanels(toolbar);
	stampHomes(toolbar);
	const groups = new Map<string, HTMLElement>();
	const native: RibbonKeys[] = [];
	for (const [tab, list] of ownGroups(panels, toolbar)) {
		list.sort(byStamp(GROUP_ORDER));
		for (const group of list) groups.set(groupKey(group), group);
		native.push({
			key: tab,
			groups: list.map(groupKey),
			contextual: panels.some((panel) => panel.dataset.ribbonTab === tab && isFixedPanel(panel)),
		});
	}
	const arranged = arrangeRibbonKeys(native, layout);
	for (const group of groups.values()) {
		arrangeCommands(group, entryOf(layout.commands, groupKey(group)));
		nameGroup(group, entryOf(layout.names, groupKey(group)));
	}
	// A tab the user removed goes with its panel, so Word's groups leave it first.
	const tabs = new Set(arranged.map(({ key }) => key));
	const homes = new Map(panels.map((panel) => [panel.dataset.ribbonTab, panel]));
	for (const group of groups.values())
		if (!tabs.has(group.parentElement?.dataset.ribbonTab ?? ''))
			homes.get(homeOf(group))?.append(group);
	for (const [key, group] of customGroups(toolbar, layout, arranged)) groups.set(key, group);
	applyTabPanels(toolbar, layout, (key) => createTab(key, localeOf(toolbar)));
	const shown = new Map(layoutPanels(toolbar).map((panel) => [panel.dataset.ribbonTab, panel]));
	for (const { key, groups: keys } of arranged) {
		const panel = shown.get(key);
		if (panel)
			placeInOrder(
				panel,
				keys.map((group) => groups.get(group)!),
			);
	}
	for (const [key, group] of groups)
		if (group.dataset.customGroup)
			fillCustomGroup(toolbar, group, entryOf(layout.commands, key) ?? []);
}

/** Word's own ribbon for Customize Ribbon, without the commands a host `policy` took away. */
export function ribbonCatalog(toolbar: HTMLElement, policy: ReadonlySet<string>): RibbonCatalog {
	const seen = new Set(policy);
	const panels = ownPanels(toolbar);
	const homes = ownGroups(panels, toolbar);
	return panels.flatMap((panel) => {
		if (inHostHiddenTab(panel)) return [];
		const key = panel.dataset.ribbonTab ?? '';
		const groups = [...(homes.get(key) ?? [])].sort(byStamp(GROUP_ORDER)).flatMap((group) => {
			const units = [...commandUnits(group)].sort((a, b) => byStamp(COMMAND_ORDER)(a.unit, b.unit));
			const commands = units.flatMap(({ id, unit }): RibbonCatalogCommand[] => {
				const parts = commandControls(unit).flatMap(({ id: part, control }) => {
					if (seen.has(part)) return [];
					seen.add(part);
					return [{ id: part, label: control.getAttribute('aria-label') ?? part }];
				});
				if (!parts[0]) return [];
				return [{ id, label: parts[0].label, parts, addable: isPlainCommand(unit) }];
			});
			if (!commands.length) return [];
			const label = ownText(group, group.dataset.caption ?? group.dataset.label ?? '');
			return [{ key: groupKey(group), label, commands }];
		});
		// Draw fills its tab when it first opens; until then the tab is listed without groups.
		const unfilled = !homes.get(key)?.length && !('contextual' in panel.dataset);
		return groups.length || unfilled
			? [
					{
						key,
						label: ownText(panel, panel.dataset.label ?? ''),
						groups,
						contextual: 'contextual' in panel.dataset,
					},
				]
			: [];
	});
}

/** Writes the layout, arranges the ribbon with it and lets the ribbon fold its groups again. */
export function arrangeRibbon(ribbon: HTMLElement, layout: RibbonLayout): void {
	writeRibbonLayout(layout);
	closeRibbonOverflow();
	applyRibbonOrder(ribbon, layout);
	refitRibbon(ribbon);
}
