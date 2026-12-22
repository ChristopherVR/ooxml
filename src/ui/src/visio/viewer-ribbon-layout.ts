/**
 * Customize Ribbon in Visio: the order and names of the tabs, kept on this device. Which tabs show
 * stays with the other File > Options settings (`tab-<id>` in `viewer-behaviour.ts`). Groups keep
 * their tab: Visio draws a tab's groups when the tab first opens, so there is nothing to move before.
 */
import { localPreference } from '../dialog/local-preference';
import { inHostHiddenTab } from '../embedding/host-ribbon-tabs';
import { arrangeKeys, hiddenTabsOf, type RibbonCatalog } from '../ribbon/customize/arrange';
import type {
	OfficeUiRibbonCustomizer,
	RibbonLayoutChangeEvent,
} from '../ribbon/customize/customizer';
import {
	EMPTY_RIBBON_LAYOUT,
	isEmptyRibbonLayout,
	normalizeRibbonLayout,
	type RibbonLayout,
} from '../ribbon/customize/layout';
import { applyTabPanels, ownPanels, ownText, rename } from '../ribbon/customize/tab-panels';
import { CUSTOMIZABLE_TABS, DEFAULT_BEHAVIOUR, type VisioBehaviour } from './viewer-behaviour';

export const RIBBON_LAYOUT_KEY = 'ooxml.visio.ribbonLayout';

/** Only the tabs' order and names; what else a stored layout has does not apply to Visio. */
const tabsOf = (value: unknown): RibbonLayout => {
	const { tabs, names } = normalizeRibbonLayout(value);
	return { ...EMPTY_RIBBON_LAYOUT, tabs, names };
};
const preference = localPreference(RIBBON_LAYOUT_KEY, tabsOf);
export const readRibbonLayout = preference.get;
export const writeRibbonLayout = preference.set;

const arranged = new WeakSet<HTMLElement>();

/** Orders and names the tabs of `ribbon` as the user chose. */
export function applyRibbonLayout(ribbon: HTMLElement): void {
	const layout = readRibbonLayout();
	if (isEmptyRibbonLayout(layout) && !arranged.has(ribbon)) return;
	arranged.add(ribbon);
	applyTabPanels(ribbon, layout);
}

/** Puts Visio's own tab names back, so a translation does not take the user's for new wording. */
export function clearTabNames(ribbon: HTMLElement): void {
	if (!arranged.has(ribbon)) return;
	for (const panel of ownPanels(ribbon))
		rename(panel, panel.dataset.label ?? '', undefined, (text) => {
			panel.dataset.label = text;
		});
}

/** The tabs Customize Ribbon lists: File and the tabs of a selection are not among them. */
function tabCatalog(ribbon: HTMLElement): RibbonCatalog {
	const offered = new Set<string | undefined>(CUSTOMIZABLE_TABS.map(([id]) => id));
	return ownPanels(ribbon)
		.filter((panel) => offered.has(panel.dataset.ribbonTab) && !inHostHiddenTab(panel))
		.map((panel) => ({
			key: panel.dataset.ribbonTab!,
			label: ownText(panel, panel.dataset.label ?? ''),
			groups: [],
		}));
}

export const hiddenTabs = (behaviour: Readonly<VisioBehaviour>): string[] =>
	CUSTOMIZABLE_TABS.filter(([id]) => !behaviour[`tab-${id}`]).map(([id]) => id);

/** The tabs of Customize Ribbon that show, in the user's order, among those the host left. */
export function shownTabs(
	behaviour: Readonly<VisioBehaviour>,
	hostHidden: ReadonlySet<string>,
): string[] {
	const offered: string[] = CUSTOMIZABLE_TABS.map(([id]) => id).filter((id) => !hostHidden.has(id));
	const order = arrangeKeys(
		offered,
		readRibbonLayout().tabs.filter((id) => offered.includes(id)),
	);
	const hidden = hiddenTabsOf(order, {
		...EMPTY_RIBBON_LAYOUT,
		hiddenTabs: hiddenTabs(behaviour),
	});
	return order.filter((id) => !hidden.has(id));
}

/** The Options values that show every tab but `hidden`. */
export const tabValues = (hidden: readonly string[]): Record<string, boolean> =>
	Object.fromEntries(CUSTOMIZABLE_TABS.map(([id]) => [`tab-${id}`, !hidden.includes(id)]));

/** What Customize Ribbon needs of the viewer. */
export interface RibbonPaneHost {
	readonly ribbon: HTMLElement;
	locale(): string;
	behaviour(): Readonly<VisioBehaviour>;
	/** Shows every tab of Customize Ribbon but `hidden`. */
	hideTabs(hidden: readonly string[]): void;
}

/** The Customize Ribbon page. Its edits show at once; the dialog's Cancel takes them back. */
export function createRibbonPane(doc: Document, host: RibbonPaneHost): HTMLElement {
	const customizer = doc.createElement('office-ui-ribbon-customizer') as OfficeUiRibbonCustomizer;
	customizer.product = 'visio';
	customizer.tabsOnly = true;
	customizer.locale = host.locale();
	customizer.catalog = tabCatalog(host.ribbon);
	customizer.layout = { ...readRibbonLayout(), hiddenTabs: hiddenTabs(host.behaviour()) };
	customizer.addEventListener('office-ribbon-layout', (event) => {
		const { layout, reset } = (event as RibbonLayoutChangeEvent).detail;
		// Visio starts without the Developer tab, so its own ribbon is not the empty layout.
		const next = reset ? { ...layout, hiddenTabs: hiddenTabs(DEFAULT_BEHAVIOUR) } : layout;
		if (reset) customizer.layout = next;
		writeRibbonLayout(tabsOf(next));
		applyRibbonLayout(host.ribbon);
		host.hideTabs(next.hiddenTabs);
	});
	return customizer;
}
