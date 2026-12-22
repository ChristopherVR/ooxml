import type {
	PptxUiRibbonCustomizer,
	RibbonLayoutChangeEvent,
	ToolbarActionId,
	ViewerOptionsStore,
} from 'ooxml-ui/pptx';
import { buildRibbonCustomizerState, SHORTCUT_REFERENCE_ITEMS } from 'ooxml-ui/pptx';

import type { Translator } from '../../i18n';
import { createEl } from '../../render';

/**
 * Options > Customize Ribbon: the shared customizer for PowerPoint's tabs and the
 * keyboard-shortcut reference; `hiddenActions` names the tabs the host hid.
 * Vanilla counterpart of React's `OptionsRibbonPane`.
 */
export function renderRibbonPane(
	doc: Document,
	t: Translator,
	parent: HTMLElement,
	store: ViewerOptionsStore,
	hiddenActions?: readonly ToolbarActionId[],
): void {
	const section = createEl(doc, 'section', 'pptxv-options-section');
	const title = createEl(doc, 'h3');
	title.textContent = t('pptx.options.ribbon.tabsTitle');
	const customizer = doc.createElement('pptx-ui-ribbon-customizer') as PptxUiRibbonCustomizer;
	customizer.state = buildRibbonCustomizerState(store.getOptions().ribbon, t, hiddenActions);
	customizer.addEventListener('office-ribbon-layout', (event) => {
		store.setRibbonLayout((event as RibbonLayoutChangeEvent).detail.layout);
	});
	section.append(title, customizer);
	parent.appendChild(section);

	appendShortcutReference(doc, t, parent);
}

/** The keyboard-shortcut reference list (shared with the ribbon tab schema's special section). */
export function appendShortcutReference(doc: Document, t: Translator, parent: HTMLElement): void {
	const section = createEl(doc, 'section', 'pptxv-options-section');
	const title = createEl(doc, 'h3');
	title.textContent = t('pptx.settings.keyboardShortcuts');
	section.appendChild(title);
	const list = createEl(doc, 'div', 'pptxv-shortcut-list');
	for (const { actionKey, shortcut } of SHORTCUT_REFERENCE_ITEMS) {
		const row = createEl(doc, 'div');
		const action = createEl(doc, 'span');
		action.textContent = t(actionKey);
		const keys = createEl(doc, 'kbd');
		keys.textContent = shortcut;
		row.append(action, keys);
		list.appendChild(row);
	}
	section.appendChild(list);
	parent.appendChild(section);
}
