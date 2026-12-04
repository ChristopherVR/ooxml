import { buildRibbonPanels, createRibbon } from '../ribbon';

/**
 * The Visio ribbon with every tab built (as Tell me builds it), for tests that drive one module
 * without the viewer element, which otherwise builds a tab the first time it shows.
 */
export function fullRibbon(doc: Document): HTMLElement {
	const ribbon = createRibbon(doc);
	buildRibbonPanels(ribbon);
	return ribbon;
}

/** Click tab `tab` of the viewer's ribbon, as a user opens it (which builds its commands). */
export function openRibbonTab(root: ParentNode, tab: string): void {
	const ribbon = root.querySelector<HTMLElement & { tabButton(tab: string): HTMLElement | null }>(
		'office-ui-ribbon',
	)!;
	const button = ribbon.tabButton(tab);
	if (!button) throw new Error(`The ribbon shows no ${tab} tab.`);
	button.click();
}
