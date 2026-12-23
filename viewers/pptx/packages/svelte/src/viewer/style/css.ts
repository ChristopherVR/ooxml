import { cssDeclarationValue, type CssStyleMap } from 'ooxml-ui/pptx';

/**
 * Convert the shared render helpers' camelCase style maps (`CssStyleMap`)
 * into inline `style` attribute strings, which is how Svelte binds dynamic
 * styles. React/Vue spread the maps directly; this is the Svelte adapter.
 */

/** camelCase (or vendor-prefixed `WebkitFoo`) property name to CSS kebab-case. */
export function cssPropertyName(key: string): string {
	if (key.startsWith('--')) {
		return key;
	}
	// `WebkitMaskImage` -> `-webkit-mask-image`; `zIndex` -> `z-index`.
	return key.replace(/[A-Z]/gu, (match) => `-${match.toLowerCase()}`);
}

/**
 * Serialise a style map into a `style` attribute string. A value that would not stay inside its
 * own property is left out, as setting the property through the DOM would leave it out.
 */
export function styleToString(style: CssStyleMap | undefined): string {
	if (!style) {
		return '';
	}
	const declarations: string[] = [];
	for (const [key, value] of Object.entries(style)) {
		if (value === undefined || value === null || value === '') {
			continue;
		}
		const text = cssDeclarationValue(String(value));
		if (text !== undefined) {
			declarations.push(`${cssPropertyName(key)}: ${text}`);
		}
	}
	return declarations.join('; ');
}

/** Merge any number of style maps (later maps win) into one attribute string. */
export function mergeStyles(...styles: Array<CssStyleMap | undefined>): CssStyleMap {
	const merged: CssStyleMap = {};
	for (const style of styles) {
		if (style) {
			Object.assign(merged, style);
		}
	}
	return merged;
}
