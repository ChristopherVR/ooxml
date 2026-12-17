/**
 * The viewer's host theme, DOM-free: the light/dark mode a host scopes to one viewer and the
 * colour overrides it may pass. `<visio-viewer>` maps the mode to a scoped `data-office-theme`
 * (the shared `--office-*` tokens) and the overrides to its `--vv-*` custom properties.
 *
 * @module visio/ui/theme
 */

/** `light` or `dark` scope the shared Office tokens to one viewer; `auto` inherits the page's. */
export type VisioThemeMode = 'light' | 'dark' | 'auto';
export const VISIO_THEME_MODES: readonly VisioThemeMode[] = ['light', 'dark', 'auto'];

/** Unknown values fall back to `auto`, which follows the enclosing Office theme and the OS. */
export function normalizeVisioThemeMode(value: unknown): VisioThemeMode {
	return VISIO_THEME_MODES.includes(value as VisioThemeMode) ? (value as VisioThemeMode) : 'auto';
}

/**
 * Colour overrides, one per `--vv-*` custom property (`statusBackground` is
 * `--vv-status-background`). Each wins over the shared `--office-*` token it would inherit, in
 * light and dark alike. Any CSS colour (or, for `font` and `shadow`, any value of that property).
 */
export interface VisioThemeColors {
	font?: string;
	background?: string;
	surface?: string;
	secondary?: string;
	ink?: string;
	muted?: string;
	border?: string;
	accent?: string;
	accentSoft?: string;
	accentInk?: string;
	accentText?: string;
	focus?: string;
	danger?: string;
	shadow?: string;
	statusBackground?: string;
	statusInk?: string;
}
export const VISIO_THEME_COLOR_KEYS = [
	'font',
	'background',
	'surface',
	'secondary',
	'ink',
	'muted',
	'border',
	'accent',
	'accentSoft',
	'accentInk',
	'accentText',
	'focus',
	'danger',
	'shadow',
	'statusBackground',
	'statusInk',
] as const satisfies readonly (keyof VisioThemeColors)[];
const allColorKeys: Record<
	Exclude<keyof VisioThemeColors, (typeof VISIO_THEME_COLOR_KEYS)[number]>,
	never
> = {};
void allColorKeys;

const kebab = (key: string): string => key.replace(/[A-Z]/gu, (char) => `-${char.toLowerCase()}`);

/**
 * The custom properties for `colors`: blank and non-string values are skipped, and a value that
 * could close the declaration (`;`, braces) is refused so a host string never injects CSS.
 */
export function visioThemeColorVars(
	colors: Readonly<VisioThemeColors> | null | undefined,
): Record<string, string> {
	const vars: Record<string, string> = {};
	if (!colors) return vars;
	for (const key of VISIO_THEME_COLOR_KEYS) {
		const value: unknown = colors[key];
		if (typeof value !== 'string') continue;
		const trimmed = value.trim();
		if (trimmed && !/[;{}]/u.test(trimmed)) vars[`--vv-${kebab(key)}`] = trimmed;
	}
	return vars;
}
