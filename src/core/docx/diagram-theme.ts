// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Connects the document theme to the neutral DrawingML colour resolver, so a cached SmartArt
// drawing's `a:schemeClr` colours resolve the way the rest of the document's do.
import {
	resolveDrawingColor,
	type DrawingColorTheme,
	type ResolvedDrawingColor,
} from '../drawingml/drawing-color';
import { themeColorSlotFor } from '../drawingml/theme-color';
import type { DrawingColor } from '../drawingml/types';
import { defaultWordTheme } from './default-theme';
import type { ThemeCatalog } from './theme-model';

/** A `DrawingColorTheme` over the document theme, honouring the `clrSchemeMapping` of `settings.xml`. */
export function diagramColorTheme(theme: ThemeCatalog | undefined): DrawingColorTheme {
	return {
		scheme(name) {
			if (!theme) return undefined;
			const slot = themeColorSlotFor(name, theme.colorMapping);
			const hex = slot ? theme.colors[slot] : undefined;
			return hex ? `#${hex.replace(/^#/, '').toUpperCase()}` : undefined;
		},
	};
}

/** Resolves a colour of a diagram's cached drawing against the document theme. */
export function resolveDiagramColor(
	color: DrawingColor,
	theme: ThemeCatalog | undefined,
): ResolvedDrawingColor | undefined {
	return resolveDrawingColor(color, diagramColorTheme(theme));
}

/** Scheme colour names a SmartArt drawing may reference (plus the mapped `tx1`/`bg1` aliases). */
const DIAGRAM_SCHEME_NAMES = [
	'dk1',
	'lt1',
	'dk2',
	'lt2',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
	'hlink',
	'folHlink',
	'tx1',
	'bg1',
	'tx2',
	'bg2',
];

/** The document theme's scheme colours by name (`accent1` -> `#4472C4`), as SmartArt layouts take them. */
export function diagramSchemeColors(theme: ThemeCatalog | undefined): Record<string, string> {
	const colors = diagramColorTheme(theme);
	const scheme: Record<string, string> = {};
	for (const name of DIAGRAM_SCHEME_NAMES) {
		const hex = colors.scheme(name);
		if (hex) scheme[name] = hex;
	}
	return scheme;
}

let officeScheme: Record<string, string> | undefined;

/**
 * The scheme colours a picture's effects resolve against: the document's, or Office's default ones
 * in a document without a theme part, which is also the theme such a document is saved with.
 */
export function pictureSchemeColors(theme: ThemeCatalog | undefined): Record<string, string> {
	return theme
		? diagramSchemeColors(theme)
		: (officeScheme ??= diagramSchemeColors(defaultWordTheme()));
}
