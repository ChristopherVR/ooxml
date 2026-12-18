// How `<visio-viewer>` takes the page-wide theme, colours and locale of an `OfficeDefaultsProvider`
// (`ooxml-ui/bindings/defaults`). Every adapter passes these rules.
import type { DefaultRules, OfficeThemeColors } from 'ooxml-ui/bindings/defaults';
import type { VisioThemeColors } from 'ooxml-ui/visio';

/**
 * The shared colour names and what each is called here. Visio's `muted` is a text colour and its
 * `accent` is the brand colour, so neither takes the shared value of the same name.
 */
const VISIO_COLOR_OF = {
	background: 'background',
	card: 'surface',
	secondary: 'secondary',
	foreground: 'ink',
	mutedForeground: 'muted',
	border: 'border',
	primary: 'accent',
	primaryForeground: 'accentInk',
	primaryInk: 'accentText',
	accent: 'accentSoft',
	ring: 'focus',
	destructive: 'danger',
} as const satisfies Partial<Record<keyof OfficeThemeColors, keyof VisioThemeColors>>;

function toVisioColors(colors: OfficeThemeColors): VisioThemeColors {
	const mapped: VisioThemeColors = {};
	for (const [from, to] of Object.entries(VISIO_COLOR_OF)) {
		const value = colors[from];
		if (value !== undefined) mapped[to] = value;
	}
	return mapped;
}

/**
 * The `rest` values are what an untouched viewer has, so a provider that gives no colours or no
 * locale changes nothing. An empty locale clears the viewer's own: it then follows File > Options,
 * `lang`, the page and the browser, which `en` would override.
 */
export const VISIO_DEFAULT_RULES: DefaultRules = {
	theme: { from: 'theme', rest: 'auto' },
	themeColors: { from: 'themeColors', rest: null, map: toVisioColors },
	locale: { from: 'locale', rest: '' },
};
