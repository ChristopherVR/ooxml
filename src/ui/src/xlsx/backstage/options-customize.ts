/** File > Options > Customize Ribbon: the shared customizer over Excel's own ribbon. */
import { ribbonTabs } from 'ooxml-core/xlsx/ui';
import {
	defineRibbonCustomizer,
	type OfficeUiRibbonCustomizer,
	type RibbonLayoutChangeEvent,
} from '../../ribbon/customize/customizer';
import { readRibbonLayout, ribbonCatalog } from '../ribbon/user-layout';
import type { BackstageHost } from './parts';

/**
 * Draws Customize Ribbon into `pane`, the slot the Options dialog shows for the category. The
 * layout is kept on this device (`ooxml.xlsx.ribbonLayout`); unchecked commands also go into
 * `hiddenActions` (and the `ribbon-customize` event).
 */
export function renderCustomizeRibbon(pane: HTMLElement, host: BackstageHost): void {
	defineRibbonCustomizer();
	const layout = readRibbonLayout();
	const policy = host.customization?.();
	const removed = new Set<string>(policy?.commands);
	const customizer = pane.ownerDocument.createElement(
		'office-ui-ribbon-customizer',
	) as OfficeUiRibbonCustomizer;
	customizer.product = 'excel';
	customizer.locale = host.ctx.locale();
	customizer.catalog = ribbonCatalog(host.ctx, ribbonTabs(), {
		hiddenTabs: policy?.hiddenTabs ?? new Set<string>(),
		isHidden: (id) => removed.has(id),
	});
	customizer.layout = {
		...layout,
		hidden: [...new Set([...host.hiddenActions(), ...layout.hidden])],
	};
	customizer.addEventListener('office-ribbon-layout', (event) => {
		const next = (event as RibbonLayoutChangeEvent).detail.layout;
		host.setRibbonLayout?.(next);
		host.setHiddenActions([...next.hidden]);
	});
	pane.replaceChildren(customizer);
}
