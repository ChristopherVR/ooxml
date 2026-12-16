/**
 * The theme-coloured "Preset gradients" gallery of the Office Format Shape
 * pane: five gradient kinds in each of the six accent colours of the deck's
 * theme, so a preset keeps following the theme (its stops are scheme colours
 * with `lumMod`/`lumOff`, written as `<a:schemeClr>`).
 *
 * The row names are the gallery's. ECMA-376 documents none of the presets, so
 * the stop positions, luminance steps and focus points below are our own
 * construction: light-to-mid accent tints for the linear rows and a light
 * centre fading to the accent for the spotlight and radial rows. They are not
 * measured from Office and are not claimed to match it stop for stop.
 *
 * The data is format-neutral (scheme names and fractions only); each product
 * resolves the colours against its own theme.
 *
 * @module drawingml/theme-gradient-presets
 */
import type { RectGradientDirection } from './gradient-geometry';

/** The gallery's rows, top to bottom. */
export type ThemeGradientPresetKind =
	| 'light'
	| 'topSpotlight'
	| 'medium'
	| 'bottomSpotlight'
	| 'radial';

/** The accent colours, one gallery column each. */
export type ThemeGradientPresetAccent =
	| 'accent1'
	| 'accent2'
	| 'accent3'
	| 'accent4'
	| 'accent5'
	| 'accent6';

/** One stop: a position (0..1) and the accent's luminance modulation. */
export interface ThemeGradientPresetStop {
	readonly position: number;
	/** `a:lumMod` as a fraction; absent for the plain accent. */
	readonly lumMod?: number;
	/** `a:lumOff` as a fraction. */
	readonly lumOff?: number;
}

/** A preset's geometry: a linear angle, or a path type with its focus. */
export type ThemeGradientPresetGeometry =
	| { readonly type: 'linear'; readonly angle: number }
	| {
			readonly type: 'circle' | 'rect' | 'shape';
			/** The focus as fractions of the box (the `a:fillToRect` point). */
			readonly focus: { readonly x: number; readonly y: number };
			/** The matching corner or centre direction, when the focus is one. */
			readonly direction?: RectGradientDirection;
	  };

/** One gallery entry. */
export interface ThemeGradientPreset {
	/** Stable id, `<kind>-<accent>` (`light-accent1`). */
	readonly id: string;
	readonly kind: ThemeGradientPresetKind;
	readonly accent: ThemeGradientPresetAccent;
	readonly geometry: ThemeGradientPresetGeometry;
	readonly stops: readonly ThemeGradientPresetStop[];
}

export const THEME_GRADIENT_PRESET_KINDS: readonly ThemeGradientPresetKind[] = [
	'light',
	'topSpotlight',
	'medium',
	'bottomSpotlight',
	'radial',
];

export const THEME_GRADIENT_PRESET_ACCENTS: readonly ThemeGradientPresetAccent[] = [
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
];

/** "Lighter N%" as `lumMod = 1 - N`, `lumOff = N` (the theme palette's rule). */
const lighter = (position: number, percent: number): ThemeGradientPresetStop => ({
	position,
	lumMod: Math.round(100 - percent) / 100,
	lumOff: percent / 100,
});
/** "Darker N%" as `lumMod = 1 - N`. */
const darker = (position: number, percent: number): ThemeGradientPresetStop => ({
	position,
	lumMod: Math.round(100 - percent) / 100,
});
const accent = (position: number): ThemeGradientPresetStop => ({ position });

// Our own construction; see the module comment.
const SPOTLIGHT_STOPS = [lighter(0, 80), lighter(0.5, 40), accent(1)];
const KIND_SHAPES: Readonly<
	Record<
		ThemeGradientPresetKind,
		{ geometry: ThemeGradientPresetGeometry; stops: readonly ThemeGradientPresetStop[] }
	>
> = {
	light: {
		geometry: { type: 'linear', angle: 90 },
		stops: [lighter(0, 95), lighter(0.74, 55), lighter(0.83, 55), lighter(1, 70)],
	},
	topSpotlight: {
		geometry: { type: 'circle', focus: { x: 0.5, y: 0 } },
		stops: SPOTLIGHT_STOPS,
	},
	medium: {
		geometry: { type: 'linear', angle: 90 },
		stops: [lighter(0, 40), accent(0.5), darker(1, 25)],
	},
	bottomSpotlight: {
		geometry: { type: 'circle', focus: { x: 0.5, y: 1 } },
		stops: SPOTLIGHT_STOPS,
	},
	radial: {
		geometry: { type: 'circle', focus: { x: 0.5, y: 0.5 }, direction: 'center' },
		stops: [lighter(0, 60), accent(0.6), darker(1, 25)],
	},
};

/** Every preset, row by row (kind), then accent by accent. */
export const THEME_GRADIENT_PRESETS: readonly ThemeGradientPreset[] =
	THEME_GRADIENT_PRESET_KINDS.flatMap((kind) =>
		THEME_GRADIENT_PRESET_ACCENTS.map((accentName) => ({
			id: `${kind}-${accentName}`,
			kind,
			accent: accentName,
			geometry: KIND_SHAPES[kind].geometry,
			stops: KIND_SHAPES[kind].stops,
		})),
	);

/** The preset with `id`, or `undefined`. */
export function themeGradientPreset(id: string): ThemeGradientPreset | undefined {
	return THEME_GRADIENT_PRESETS.find((preset) => preset.id === id);
}

/** The `a:fillToRect` insets (fractions) that put a path gradient's focus at `focus`. */
export function gradientFocusFillToRect(focus: { x: number; y: number }): {
	l: number;
	t: number;
	r: number;
	b: number;
} {
	return { l: focus.x, t: focus.y, r: 1 - focus.x, b: 1 - focus.y };
}
