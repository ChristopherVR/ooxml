/** The user's Customize Ribbon layout over Excel's ribbon, which is a list of tab descriptions. */
import { isMenuSeparator, type EditorContext } from 'ooxml-core/xlsx/ui';
import type { RibbonControl, RibbonGroup, RibbonTab } from 'ooxml-core/xlsx/ui';
import { localPreference } from '../../dialog/local-preference';
import {
	arrangeKeys,
	arrangeRibbonKeys,
	hiddenTabsOf,
	type RibbonCatalog,
	type RibbonCatalogCommand,
} from '../../ribbon/customize/arrange';
import { customName } from '../../ribbon/customize/custom-names';
import {
	entryOf,
	isCustomGroup,
	isCustomTab,
	isEmptyRibbonLayout,
	normalizeRibbonLayout,
	type RibbonLayout,
} from '../../ribbon/customize/layout';

/**
 * The localStorage key of the layout. Tabs are named by their id, groups by `<tab id>:<group id>`
 * and commands by their command id, whatever the language.
 */
export const RIBBON_LAYOUT_KEY = 'ooxml.xlsx.ribbonLayout';

const preference = localPreference(RIBBON_LAYOUT_KEY, normalizeRibbonLayout);
export const readRibbonLayout = preference.get;
export const writeRibbonLayout = preference.set;

const groupKey = (tab: RibbonTab, group: RibbonGroup) => `${tab.id}:${group.id}`;

/** Every command id a control (and its menu) runs. */
function commandsOf(control: RibbonControl): string[] {
	switch (control.kind) {
		case 'stack':
			return control.controls.flatMap(commandsOf);
		case 'separator':
			return [];
		case 'menu':
			return control.items.flatMap((item) => (isMenuSeparator(item) ? [] : [item.command]));
		case 'split':
			return [
				control.command,
				...control.menu.flatMap((item) => (isMenuSeparator(item) ? [] : [item.command])),
			];
		default:
			return [control.command];
	}
}

/** What a control is named by in a layout: its command, or a menu's label. */
const controlKey = (control: RibbonControl): string =>
	control.kind === 'menu' ? `menu:${control.label}` : (commandsOf(control)[0] ?? '');

/** The controls that move: those of a group and of its stacks. */
const movable = (controls: readonly RibbonControl[]): RibbonControl[] =>
	controls.flatMap((control) =>
		control.kind === 'separator'
			? []
			: control.kind === 'stack'
				? movable(control.controls)
				: [control],
	);

/** The same rows and stacks with the movable controls taken from `next`, one after the other. */
const refill = (
	controls: readonly RibbonControl[],
	next: Iterator<RibbonControl>,
): RibbonControl[] =>
	controls.map((control) =>
		control.kind === 'separator'
			? control
			: control.kind === 'stack'
				? { ...control, controls: refill(control.controls, next) }
				: (next.next().value as RibbonControl),
	);

function arrangeControls(
	group: RibbonGroup,
	saved: readonly string[] | undefined,
): RibbonControl[] {
	if (!saved?.length) return group.controls;
	const controls = new Map(
		movable(group.controls).map((control) => [controlKey(control), control]),
	);
	// Two controls of one command cannot be told apart, so such a group keeps its order.
	if (controls.size !== movable(group.controls).length) return group.controls;
	const order = arrangeKeys(
		[...controls.keys()],
		saved.filter((key) => controls.has(key)),
	);
	return refill(group.controls, order.map((key) => controls.get(key)!)[Symbol.iterator]());
}

/** The buttons a group of the user's can hold, by command id. */
function plainControls(tabs: readonly RibbonTab[], fixed: (tab: RibbonTab) => boolean) {
	return new Map(
		tabs
			.filter((tab) => !fixed(tab))
			.flatMap((tab) => tab.groups.flatMap((group) => movable(group.controls)))
			.flatMap((control) =>
				control.kind === 'button' || control.kind === 'toggle'
					? [[control.command, control] as const]
					: [],
			),
	);
}

/** Tabs of the selection, and those the host removed, keep their groups to themselves. */
const isFixed = (hostHidden: ReadonlySet<string>) => (tab: RibbonTab) =>
	tab.contextual !== undefined || hostHidden.has(tab.id);

export interface UserRibbon {
	readonly tabs: readonly RibbonTab[];
	readonly hiddenTabs: ReadonlySet<string>;
}

/** Excel's tabs as the user arranged them. */
export function arrangeUserRibbon(
	tabs: readonly RibbonTab[],
	layout: RibbonLayout,
	hostHidden: ReadonlySet<string>,
	locale = 'en',
): UserRibbon {
	if (isEmptyRibbonLayout(layout)) return { tabs, hiddenTabs: new Set() };
	const fixed = isFixed(hostHidden);
	const plain = plainControls(tabs, fixed);
	const own = new Map(tabs.map((tab) => [tab.id, tab]));
	const groups = new Map(
		tabs.flatMap((tab) => tab.groups.map((group) => [groupKey(tab, group), group] as const)),
	);
	const named = (key: string) => {
		const caption = entryOf(layout.names, key);
		return caption === undefined ? {} : { caption };
	};
	const groupOf = (key: string): RibbonGroup => {
		const commands = entryOf(layout.commands, key);
		const native = groups.get(key);
		if (native) return { ...native, ...named(key), controls: arrangeControls(native, commands) };
		return {
			id: key,
			label: 'New Group',
			caption: customName(key, locale),
			...named(key),
			controls: (commands ?? []).flatMap((id): RibbonControl[] => {
				const control = plain.get(id);
				return control ? [{ ...control, size: 'large' } as RibbonControl] : [];
			}),
		};
	};
	const arranged = arrangeRibbonKeys(
		tabs.map((tab) => ({
			key: tab.id,
			groups: tab.groups.map((group) => groupKey(tab, group)),
			contextual: fixed(tab),
		})),
		layout,
	).map(({ key, groups: keys }): RibbonTab => ({
		...(own.get(key) ?? { id: key, label: 'New Tab', caption: customName(key, locale) }),
		...named(key),
		// An empty group of the user's draws nothing, like one whose commands are all hidden.
		groups: keys.filter((group) => groups.has(group) || isCustomGroup(group)).map(groupOf),
	}));
	const order = arranged.filter((tab) => !fixed(tab)).map(({ id }) => id);
	return { tabs: arranged, hiddenTabs: hiddenTabsOf(order, layout) };
}

/** Excel's own ribbon for Customize Ribbon, without what the host took away. */
export function ribbonCatalog(
	ctx: EditorContext,
	tabs: readonly RibbonTab[],
	policy: { hiddenTabs: ReadonlySet<string>; isHidden(id: string): boolean },
): RibbonCatalog {
	const seen = new Set<string>();
	const plain = plainControls(tabs, isFixed(policy.hiddenTabs));
	return tabs
		.filter((tab) => !isCustomTab(tab.id) && !policy.hiddenTabs.has(tab.id))
		.map((tab) => ({
			key: tab.id,
			label: ctx.t(tab.label),
			contextual: tab.contextual !== undefined,
			groups: tab.groups.flatMap((group) => {
				const commands = movable(group.controls).flatMap((control): RibbonCatalogCommand[] => {
					const parts = commandsOf(control).flatMap((id) => {
						const command = ctx.commands.get(id);
						if (!command || seen.has(id) || policy.isHidden(id)) return [];
						seen.add(id);
						return [{ id, label: ctx.t(command.label) }];
					});
					if (!parts[0]) return [];
					const id = controlKey(control);
					const label = control.kind === 'menu' ? ctx.t(control.label) : parts[0].label;
					return [{ id, label, parts, addable: plain.has(id) }];
				});
				return commands.length
					? [{ key: groupKey(tab, group), label: ctx.t(group.label), commands }]
					: [];
			}),
		}))
		.filter((tab) => tab.groups.length > 0);
}
