import {
	cssDeclarationValue,
	cssPropertyName,
	ownDeclarations,
	type CssStyleMap,
	type StyleDeclarations,
} from 'ooxml-ui/pptx';

export { cssPropertyName };

/**
 * Convert the shared render helpers' camelCase style maps (`CssStyleMap`)
 * into inline `style` attribute strings, which is how Svelte binds dynamic
 * styles. React/Vue spread the maps directly; this is the Svelte adapter.
 */

/**
 * Serialise a style map into a `style` attribute string. A value that would not stay inside its
 * own property is left out, as setting the property through the DOM would leave it out. Every
 * `style` a template builds from the model goes through here, never through a template literal.
 */
export function styleToString(style: StyleDeclarations | undefined): string {
	return style
		? ownDeclarations(style)
				.map(([name, value]) => `${name}: ${value}`)
				.join('; ')
		: '';
}

/**
 * One value for a `style:` directive, which Svelte writes into the same attribute text: the value,
 * or `undefined` (no declaration) when it would not stay inside its own property.
 */
export function ownStyleValue(value: string | number | undefined): string | undefined {
	return value === undefined || value === '' ? undefined : cssDeclarationValue(String(value));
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
