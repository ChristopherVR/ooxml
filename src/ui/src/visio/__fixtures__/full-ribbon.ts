import { buildRibbonPanels, createRibbon } from '../ribbon';
import { buildAllMenuContent } from '../ribbon-menu-content';

/**
 * The Visio ribbon with every tab and menu built (as Tell me builds it), for tests that drive one
 * module without the viewer element, which otherwise builds a tab the first time it shows and a
 * menu's items the first time it opens.
 */
export function fullRibbon(doc: Document): HTMLElement {
	const ribbon = createRibbon(doc);
	buildRibbonPanels(ribbon);
	buildAllMenuContent(ribbon);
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

/**
 * Open ribbon menu `menu` (its `data-menu` id) from its arrow, as a user does, which builds its
 * items the first time.
 */
export function openRibbonMenu(root: ParentNode, menu: string): void {
	const button = root.querySelector<HTMLElement>(`[data-menu="${menu}"]`);
	if (!button) throw new Error(`The ribbon shows no ${menu} menu.`);
	button.shadowRoot!.querySelector<HTMLButtonElement>('.caret')!.click();
}
