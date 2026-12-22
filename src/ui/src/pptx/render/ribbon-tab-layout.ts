/**
 * Options > Customize Ribbon in PowerPoint: the order and names of the tabs, beside the tabs the
 * user hid (`ribbon.hiddenTabIds`). File is always first and keeps its name. The bindings draw the
 * groups of a tab themselves, so a group keeps its tab.
 *
 * @module render/ribbon-tab-layout
 */
import { arrangeKeys, hiddenTabsOf, type RibbonCatalog } from '../../ribbon/customize/arrange';
import {
	EMPTY_RIBBON_LAYOUT,
	entryOf,
	isEmptyRibbonLayout,
	normalizeRibbonLayout,
	type RibbonLayout,
} from '../../ribbon/customize/layout';
import type { ViewerRibbonOptions } from './options/viewer-options';
import type { ToolbarActionId, ToolbarTabDefinition, ToolbarTabId } from './toolbar-actions';
import { filterVisibleTabs, TOOLBAR_TABS } from './toolbar-actions';

export type { RibbonLayout } from '../../ribbon/customize/layout';

/** What `<pptx-ui-ribbon-customizer>` draws. */
export interface RibbonCustomizerState {
	readonly catalog: RibbonCatalog;
	readonly layout: RibbonLayout;
	readonly locale: string;
	readonly translate: (key: string) => string;
}

/** The order and names kept in `ribbon.tabLayout`; anything unreadable changes nothing. */
export function parseRibbonTabLayout(text: string | undefined): RibbonLayout {
	if (!text) return EMPTY_RIBBON_LAYOUT;
	try {
		const { tabs, names } = normalizeRibbonLayout(JSON.parse(text));
		return { ...EMPTY_RIBBON_LAYOUT, tabs, names };
	} catch {
		return EMPTY_RIBBON_LAYOUT;
	}
}

const movableIds = (tabs: readonly ToolbarTabDefinition[]): string[] =>
	tabs.map((tab) => tab.id).filter((id) => id !== 'file');

/** `tabs` in the user's order, File first. */
export function orderRibbonTabs(
	tabs: readonly ToolbarTabDefinition[],
	layout: RibbonLayout,
): ToolbarTabDefinition[] {
	const ids = movableIds(tabs);
	const byId = new Map<string, ToolbarTabDefinition>(tabs.map((tab) => [tab.id, tab]));
	return [
		...tabs.filter((tab) => tab.id === 'file'),
		...arrangeKeys(
			ids,
			layout.tabs.filter((id) => ids.includes(id)),
		).map((id) => byId.get(id)!),
	];
}

/** The user's name for a tab, if they gave it one. */
export const ribbonTabName = (layout: RibbonLayout, id: string): string | undefined =>
	id === 'file' ? undefined : entryOf(layout.names, id);

/**
 * The tabs Customize Ribbon hides among those the host left (`hiddenActions`). The ribbon keeps one
 * of them beside File: when all are unticked, the first shows.
 */
export function userHiddenTabs(
	ribbon: { readonly hiddenTabIds: Iterable<string>; readonly tabLayout?: string | undefined },
	hiddenActions?: readonly ToolbarActionId[],
	tabs: readonly ToolbarTabDefinition[] = TOOLBAR_TABS,
): ToolbarTabId[] {
	const order = orderRibbonTabs(
		filterVisibleTabs(tabs, hiddenActions),
		parseRibbonTabLayout(ribbon.tabLayout),
	)
		.map(({ id }) => id)
		.filter((id) => id !== 'file');
	const hidden = hiddenTabsOf(order, {
		...EMPTY_RIBBON_LAYOUT,
		hiddenTabs: [...ribbon.hiddenTabIds],
	});
	return order.filter((id) => hidden.has(id));
}

/** The Customize Ribbon pane's state from the current options, without the tabs the host hid. */
export function buildRibbonCustomizerState(
	ribbon: ViewerRibbonOptions,
	translate: (key: string) => string,
	hiddenActions?: readonly ToolbarActionId[],
): RibbonCustomizerState {
	return {
		catalog: filterVisibleTabs(TOOLBAR_TABS, hiddenActions)
			.filter((tab) => tab.id !== 'file')
			.map((tab) => ({
				key: tab.id,
				label: translate(tab.labelKey),
				groups: [],
			})),
		layout: { ...parseRibbonTabLayout(ribbon.tabLayout), hiddenTabs: [...ribbon.hiddenTabIds] },
		locale: translate('pptx.addIns.manifestLocale'),
		translate,
	};
}

/** The ribbon options that keep `layout`. */
export function ribbonOptionsOf(layout: RibbonLayout): ViewerRibbonOptions {
	const ids = movableIds(TOOLBAR_TABS);
	const hidden = hiddenTabsOf(
		orderRibbonTabs(TOOLBAR_TABS, layout)
			.slice(1)
			.map(({ id }) => id),
		layout,
	);
	const kept = {
		...EMPTY_RIBBON_LAYOUT,
		tabs: layout.tabs.filter((id) => ids.includes(id)),
		names: Object.fromEntries(Object.entries(layout.names).filter(([id]) => ids.includes(id))),
	};
	return {
		hiddenTabIds: TOOLBAR_TABS.map(({ id }) => id).filter((id) => hidden.has(id)),
		tabLayout: isEmptyRibbonLayout(kept)
			? ''
			: JSON.stringify({ tabs: kept.tabs, names: kept.names }),
	};
}
