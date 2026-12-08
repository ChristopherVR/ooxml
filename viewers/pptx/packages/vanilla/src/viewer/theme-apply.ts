import type { ViewerTheme } from 'ooxml-ui/pptx';
import { defaultCssVars, themeToCssVars } from 'ooxml-ui/pptx';
import { LEGACY_OFFICE_THEME_TOKENS } from 'ooxml-ui/theme';

/**
 * Apply a `ViewerTheme` to the viewer root as inline `--pptx-*` custom
 * properties (over the stylesheet defaults), removing whatever the previous
 * theme set. Returns the list of property names now applied, to be passed
 * back on the next call.
 */
export function applyThemeVars(
	root: HTMLElement,
	theme: ViewerTheme | undefined,
	previouslyApplied: readonly string[],
): string[] {
	for (const key of previouslyApplied) {
		root.style.removeProperty(key);
	}
	const vars = themeToCssVars(theme);
	for (const [key, value] of Object.entries(vars)) {
		root.style.setProperty(key, value);
	}
	return Object.keys(vars);
}

const PORTAL_THEME_PROPERTIES = new Set([
	...Object.keys(defaultCssVars()),
	...Object.keys(LEGACY_OFFICE_THEME_TOKENS).map((key) => `--pptx-${key}`),
	...Object.values(LEGACY_OFFICE_THEME_TOKENS),
]);

/** Copy the active viewer theme to overlays mounted outside its root. */
export function copyPortalTheme(
	host: HTMLElement | null | undefined,
	...portals: HTMLElement[]
): void {
	const view = host?.ownerDocument.defaultView;
	if (!host || !view) {
		return;
	}
	const computed = view.getComputedStyle(host);
	for (const key of PORTAL_THEME_PROPERTIES) {
		const value = computed.getPropertyValue(key).trim();
		for (const portal of portals) {
			// Don't let the body supply a token missing from the viewer.
			portal.style.setProperty(key, value || 'initial');
		}
	}
}
