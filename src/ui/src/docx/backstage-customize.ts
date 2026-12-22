import {
	defineRibbonCustomizer,
	type OfficeUiRibbonCustomizer,
	type RibbonLayoutChangeEvent,
} from '../ribbon/customize/customizer';
import type { BackstageHandlers } from './backstage-pages';
import { arrangeRibbon, readRibbonLayout, ribbonCatalog, writeRibbonLayout } from './ribbon-layout';

/**
 * Word's Customize Ribbon: the shared customizer over Word's own ribbon. Unchecked commands go into
 * `hiddenActions`; groups and tabs left empty disappear. The choices are kept on this device
 * (`ooxml.docx.ribbonLayout`) and Reset puts Word's layout back. Drawn into `host`, the pane the
 * File > Options dialog shows for the Customize Ribbon category.
 */
export function renderCustomizeRibbon(
	host: HTMLElement,
	handlers: BackstageHandlers,
	locale: string,
): void {
	defineRibbonCustomizer();
	const ribbon = handlers.ribbon();
	const layout = readRibbonLayout();
	const customizer = document.createElement(
		'office-ui-ribbon-customizer',
	) as OfficeUiRibbonCustomizer;
	customizer.product = 'word';
	customizer.locale = locale;
	// A control a host capability removed is not the user's to bring back, so it is not listed.
	if (ribbon)
		customizer.catalog = ribbonCatalog(ribbon, new Set(handlers.customization().hiddenActions));
	customizer.layout = {
		...layout,
		hidden: [...new Set([...handlers.hiddenActions(), ...layout.hidden])],
	};
	customizer.addEventListener('office-ribbon-layout', (event) => {
		const next = (event as RibbonLayoutChangeEvent).detail.layout;
		if (ribbon) arrangeRibbon(ribbon, next);
		else writeRibbonLayout(next);
		handlers.setHiddenActions([...next.hidden]);
	});
	host.replaceChildren(customizer);
}
