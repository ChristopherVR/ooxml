/** Applies the tabs of a layout to a ribbon made of `data-ribbon-tab` panels (Word, Visio). */
import { arrangeKeys } from './arrange';
import { entryOf, isCustomTab, type RibbonLayout } from './layout';

type TabsRibbon = HTMLElement & {
	setTabHidden?(tab: string, reason: string, hidden: boolean): void;
};

const USER_HIDDEN = 'user';

/** The product's own text of what the user renamed, with the name written over it. */
const renamed = new WeakMap<Element, { own: string; written: string }>();

/** The product's text of an element that shows `current`, which may be the user's name. */
export function ownText(element: Element, current: string): string {
	const before = renamed.get(element);
	return before?.written === current ? before.own : current;
}

/** Shows `name`, or the product's own text again without one. */
export function rename(
	element: Element,
	current: string,
	name: string | undefined,
	write: (text: string) => void,
): void {
	const own = ownText(element, current);
	if (name === undefined) renamed.delete(element);
	else renamed.set(element, { own, written: name });
	if ((name ?? own) !== current) write(name ?? own);
}

/** The product's and the user's panels in tab order; the tabs a host added are not among them. */
export const layoutPanels = (ribbon: HTMLElement): HTMLElement[] =>
	[...ribbon.children].filter(
		(child): child is HTMLElement =>
			child instanceof HTMLElement && !!child.dataset.ribbonTab && !('addIn' in child.dataset),
	);

/** Where the product put each of its panels. */
const places = new WeakMap<HTMLElement, number>();

/** The product's own panels in the product's order. */
export function ownPanels(ribbon: HTMLElement): HTMLElement[] {
	const panels = layoutPanels(ribbon).filter(
		(panel) => !isCustomTab(panel.dataset.ribbonTab ?? ''),
	);
	panels.forEach((panel, index) => {
		if (!places.has(panel)) places.set(panel, index);
	});
	return panels.sort((a, b) => places.get(a)! - places.get(b)!);
}

/** Puts `elements` after each other in `parent`, moving only those out of place. */
export function placeInOrder(parent: HTMLElement, elements: readonly HTMLElement[]): void {
	const first = elements[0];
	if (!first) return;
	const top = [...parent.children].find((child) => elements.includes(child as HTMLElement));
	if (!top) parent.prepend(first);
	else if (top !== first) top.before(first);
	let previous = first;
	for (const element of elements.slice(1)) {
		if (previous.nextElementSibling !== element) previous.after(element);
		previous = element;
	}
}

/**
 * Hides the tabs the user hid, except that the ribbon keeps one: when every ordinary tab that
 * nothing else hides is among them, the first of those shows. Apply it again after the other
 * reasons changed, such as `custom` for a tab whose commands the host all hides.
 */
export function hideUserTabs(ribbon: HTMLElement, hidden: readonly string[]): void {
	const reasonsOf = (panel: HTMLElement) =>
		(panel.dataset.tabHiddenBy ?? '').split(' ').filter(Boolean);
	const panels = layoutPanels(ribbon).filter((panel) => !('contextual' in panel.dataset));
	const open = panels.filter((panel) => reasonsOf(panel).every((reason) => reason === USER_HIDDEN));
	const kept = open.every((panel) => hidden.includes(panel.dataset.ribbonTab!)) ? open[0] : null;
	for (const panel of panels) {
		const key = panel.dataset.ribbonTab!;
		const hide = panel !== kept && hidden.includes(key);
		if (reasonsOf(panel).includes(USER_HIDDEN) !== hide)
			(ribbon as TabsRibbon).setTabHidden?.(key, USER_HIDDEN, hide);
	}
}

/**
 * Orders, names and hides the tabs, and adds the user's own with `create` (a product without it
 * has none). Contextual tabs stay after the others. Apply the host's hidden tabs first.
 */
export function applyTabPanels(
	ribbon: HTMLElement,
	layout: RibbonLayout,
	create?: (key: string) => HTMLElement,
): void {
	const own = ownPanels(ribbon);
	const panels = new Map(layoutPanels(ribbon).map((panel) => [panel.dataset.ribbonTab!, panel]));
	const wanted = new Set(create ? layout.tabs.filter(isCustomTab) : []);
	for (const [key, panel] of panels)
		if (isCustomTab(key) && !wanted.has(key)) {
			panel.remove();
			panels.delete(key);
		}
	for (const key of wanted) if (!panels.has(key)) panels.set(key, create!(key));
	const [fixed, movable] = [true, false].map((contextual) =>
		own
			.filter((panel) => 'contextual' in panel.dataset === contextual)
			.map((panel) => panel.dataset.ribbonTab!),
	) as [string[], string[]];
	const order = arrangeKeys(
		movable,
		layout.tabs.filter((key) => wanted.has(key) || movable.includes(key)),
	);
	placeInOrder(
		ribbon,
		[...order, ...fixed].map((key) => panels.get(key)!),
	);
	for (const [key, panel] of panels)
		rename(panel, panel.dataset.label ?? '', entryOf(layout.names, key), (text) => {
			panel.dataset.label = text;
		});
	hideUserTabs(ribbon, layout.hiddenTabs);
}
