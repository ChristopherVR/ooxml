import type { ResolvedCustomization } from 'ooxml-ui/pptx';
import {
	createRibbonControlRegionMount,
	EMPTY_RESOLVED_CUSTOMIZATION,
	RIBBON_SCOPE_ATTR,
	ribbonCustomizationCss,
} from 'ooxml-ui/pptx';

import type { RegionSupport } from '../region-set';

let scopeCounter = 0;

/** A per-viewer token for `data-pptx-ribbon-scope` (unique per chrome mount). */
export function nextRibbonScopeToken(): string {
	scopeCounter += 1;
	return `pptxv-ribbon-${scopeCounter}`;
}

export interface RibbonCustomizationStyle {
	el: HTMLStyleElement;
	token: string;
	/** Re-render the rules for a changed customisation. */
	update(resolved: ResolvedCustomization | undefined): void;
}

/**
 * Scope `root` with a fresh {@link RIBBON_SCOPE_ATTR} token and append the ONE
 * `<style>` element whose text is the shared `ribbonCustomizationCss` for
 * it, which hides every ribbon group / control the host named. A
 * customisation change rebuilds the chrome (and so this element); `update`
 * re-renders in place for callers that keep the chrome.
 */
export function mountRibbonCustomizationStyle(
	doc: Document,
	root: HTMLElement,
	resolved: ResolvedCustomization | undefined,
): RibbonCustomizationStyle {
	const token = nextRibbonScopeToken();
	root.setAttribute(RIBBON_SCOPE_ATTR, token);
	const el = doc.createElement('style');
	el.dataset.pptxRibbonCustomization = '';
	const update = (next: ResolvedCustomization | undefined): void => {
		el.textContent = ribbonCustomizationCss(next ?? EMPTY_RESOLVED_CUSTOMIZATION, token);
	};
	update(resolved);
	root.appendChild(el);
	return { el, token, update };
}

/**
 * Keep the host's replacements for single ribbon controls (`ribbon.controls`)
 * mounted beside the ones they replace, until the returned function runs. A
 * customisation change rebuilds the chrome, so the set of controls is fixed.
 */
export function mountRibbonControlRegions(
	root: HTMLElement,
	support: RegionSupport | undefined,
): () => void {
	if (!support || support.getResolved().ribbonControls.size === 0) {
		return () => undefined;
	}
	const controls = createRibbonControlRegionMount();
	const update = (): void =>
		controls.update(
			root,
			support.getResolved(),
			support.buildContext('inspector', () => undefined),
		);
	update();
	const unsubscribe = support.subscribe(update);
	return () => {
		unsubscribe();
		controls.destroy();
	};
}
