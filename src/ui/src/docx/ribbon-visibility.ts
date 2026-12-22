import { panelsOf, setTabHidden } from './ribbon-tab-api';
import { ribbonActionIdForLabel, type RibbonActionId } from 'ooxml-core/docx/ui';
import { applyRibbonOrder, readRibbonLayout } from './ribbon-layout';
import { hideUserTabs } from '../ribbon/customize/tab-panels';

const HIDDEN = 'data-dve-hidden';
const CONTROLS =
	'button[aria-label]:not(.ribbon-overflow-button), select[aria-label], input[aria-label]';
const lastSettings = new WeakMap<HTMLElement, [boolean, readonly RibbonActionId[]]>();

export function reapplyRibbonVisibility(toolbar: HTMLElement): void {
	const settings = lastSettings.get(toolbar);
	if (settings) applyRibbonVisibility(toolbar, ...settings);
}

/** Stable action id of a ribbon control (looked up from its English label, whatever the locale). */
export function ribbonControlId(control: HTMLElement): RibbonActionId | null {
	const label = control.dataset.localearialabel ?? control.getAttribute('aria-label');
	return ribbonActionIdForLabel(label);
}

/**
 * Applies `showToolbar` and `hiddenActions` to the ribbon, with the user's saved Customize Ribbon
 * layout (the commands they hid and the order they chose). Groups and tabs whose controls are all
 * hidden are hidden too, and the active tab moves to the first visible one. Unknown ids are ignored.
 */
export function applyRibbonVisibility(
	toolbar: HTMLElement,
	showToolbar: boolean,
	hiddenActions: readonly RibbonActionId[],
): void {
	lastSettings.set(toolbar, [showToolbar, hiddenActions]);
	toolbar.toggleAttribute(HIDDEN, !showToolbar);
	const layout = readRibbonLayout();
	applyRibbonOrder(toolbar, layout);
	const hidden = new Set<string>([...hiddenActions, ...layout.hidden]);
	const allHidden = (root: Element) => {
		const controls = [...root.querySelectorAll<HTMLElement>(CONTROLS)];
		return controls.length > 0 && controls.every((control) => control.hasAttribute(HIDDEN));
	};
	for (const control of toolbar.querySelectorAll<HTMLElement>(`.ribbon-panel ${CONTROLS}`))
		control.toggleAttribute(HIDDEN, hidden.has(ribbonControlId(control) ?? ''));
	for (const menu of toolbar.querySelectorAll('.ribbon-menu'))
		menu.toggleAttribute(HIDDEN, Boolean(menu.querySelector(`select[${HIDDEN}]`)));
	for (const combo of toolbar.querySelectorAll('.ribbon-combo'))
		combo.toggleAttribute(HIDDEN, Boolean(combo.querySelector(`input[${HIDDEN}]`)));
	for (const split of toolbar.querySelectorAll('.ribbon-split'))
		split
			.querySelector('[data-split-caret]')
			?.toggleAttribute(HIDDEN, Boolean(split.querySelector(`button[${HIDDEN}]`)));
	for (const split of toolbar.querySelectorAll('.ribbon-command-split')) {
		const isHidden = Boolean(split.querySelector(`button[${HIDDEN}]`));
		split.toggleAttribute(HIDDEN, isHidden);
		const menu = split.querySelector('select');
		menu?.toggleAttribute(HIDDEN, isHidden || menu.hasAttribute(HIDDEN));
	}
	for (const group of toolbar.querySelectorAll('.ribbon-group'))
		group.toggleAttribute(HIDDEN, allHidden(group));
	for (const panel of panelsOf(toolbar))
		setTabHidden(toolbar, panel.dataset.ribbonTab!, 'custom', allHidden(panel));
	hideUserTabs(toolbar, layout.hiddenTabs);
}
