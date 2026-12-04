import { applyPanelKeyTips } from './ribbon-keytips';
import { localizeWording, ribbonLocale } from './ribbon-localize';
import { refitInlineGalleries } from './ribbon-inline-galleries';
import {
	applyVisioCommandVisibility,
	type ResolvedVisioCustomization,
} from './viewer-customization';
import { applyScreenTips, type ScreenTipStyle } from './viewer-screen-tips';

/** What a panel built on first show needs from the viewer to match the rest of the ribbon. */
export interface RibbonPanelContext {
	/** The viewer's shadow root (where the inline galleries were fitted). */
	readonly root: ShadowRoot;
	/** The ribbon, which knows the language it was last translated to. */
	readonly ribbon: HTMLElement;
	readonly screenTips: ScreenTipStyle;
	readonly customization: ResolvedVisioCustomization;
}

/**
 * Gives panels the ribbon built after the viewer prepared it everything the viewer did to the
 * rest: KeyTips (from the English labels, so first), the ribbon's language, the ScreenTip style,
 * the host's capabilities and the inline galleries' width. The viewer then renders its state.
 */
export function prepareRibbonPanels(
	panels: readonly HTMLElement[],
	context: RibbonPanelContext,
): void {
	const locale = ribbonLocale(context.ribbon);
	for (const panel of panels) {
		applyPanelKeyTips(panel);
		localizeWording([panel, ...panel.querySelectorAll('*')], locale);
		applyScreenTips(panel, context.screenTips);
		applyVisioCommandVisibility(panel, context.customization);
		refitInlineGalleries(context.root, panel);
	}
}
