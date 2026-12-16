/**
 * The shape Fill options of the inspector (Format Shape > Fill & Line > Fill):
 * the fill kind (no fill, solid, gradient, picture, pattern, slide background)
 * and the plain fields each kind shows (transparency; the gradient presets,
 * type, direction and angle of `shape-fill-gradient-fields.ts`; the picture
 * tiling and stretch offsets of `shape-fill-picture-fields.ts`), as field
 * descriptors every binding draws with its one generic renderer.
 *
 * Like the Line descriptors these read a `ShapeStyle` and write a
 * `Partial<ShapeStyle>`. The compound controls (the colour pickers with their
 * theme grids, the gradient stop list, the pattern swatches and the picture
 * source) are not fields: `shape-fill-actions.ts` resolves what they show and
 * turns their events into the same style patches.
 *
 * @module render/inspector/shape-fill-fields
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import { normalizeHexColor } from 'ooxml-core/color';

import { DEFAULT_FILL_COLOR } from '../../constants';
import type {
	InspectorFieldDescriptor,
	InspectorFieldOption,
	InspectorSectionDescriptor,
} from './inspector-field-model';
import {
	SHAPE_GRADIENT_DIRECTION_FIELD,
	SHAPE_GRADIENT_KIND_FIELD,
	shapeGradientPresetField,
} from './shape-fill-gradient-fields';
import { pictureFillModeChange, SHAPE_PICTURE_FILL_FIELDS } from './shape-fill-picture-fields';
import { shapeFillStopsOf } from './shape-fill-stops';

/** The fill kinds of PowerPoint's Fill pane, in its order. */
export type ShapeFillMode = 'none' | 'solid' | 'gradient' | 'image' | 'pattern' | 'background';

/** What the Fill descriptors read and write. */
export type ShapeFillTarget = ShapeStyle | undefined;
export type ShapeFillSection = InspectorSectionDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;
type ShapeFillField = InspectorFieldDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;

/** The preset a shape switching into a pattern fill starts with. */
export const DEFAULT_PATTERN_PRESET = 'pct20';
/** The second colour of a new pattern fill. */
export const DEFAULT_PATTERN_BACKGROUND = '#ffffff';

/** The fill kinds a binding's fill select offers. */
export const SHAPE_FILL_MODE_OPTIONS: readonly InspectorFieldOption[] = [
	{ value: 'none', labelKey: 'pptx.fill.none' },
	{ value: 'solid', labelKey: 'pptx.fill.solid' },
	{ value: 'gradient', labelKey: 'pptx.fill.gradient' },
	{ value: 'image', labelKey: 'pptx.fill.picture' },
	{ value: 'pattern', labelKey: 'pptx.table.fillPattern' },
	{ value: 'background', labelKey: 'pptx.fill.slideBackground' },
];

/** Whether `color` is a colour a picker can show (not `transparent` or missing). */
export function isUsableFillColor(color: string | undefined): color is string {
	return (
		typeof color === 'string' && /^#?[0-9a-f]{3}(?:[0-9a-f]{3})?(?:[0-9a-f]{2})?$/i.test(color)
	);
}

/** The fill colour a picker shows: the shape's own, else the default fill. */
export function shapeFillColorOf(style: ShapeFillTarget): string {
	return normalizeHexColor(style?.fillColor, DEFAULT_FILL_COLOR);
}

/** The fill kind `style` paints with, as the fill select shows it. */
export function shapeFillModeOf(style: ShapeFillTarget): ShapeFillMode {
	if (style?.useBackgroundFill) {
		return 'background';
	}
	const mode = style?.fillMode;
	if (mode === 'none' || mode === 'gradient' || mode === 'image' || mode === 'pattern') {
		return mode;
	}
	if (mode === undefined && style?.fillColor === 'transparent') {
		return 'none';
	}
	return 'solid';
}

/**
 * The style change that switches `style` to fill kind `mode`. Each kind gets
 * the defaults it needs to paint: a gradient gets two stops (the current fill
 * colour to white) when it has none, a pattern its preset and second colour, a
 * picture its stretch mode. Leaving a slide background fill clears the flag.
 */
export function shapeFillModeChange(
	style: ShapeFillTarget,
	mode: ShapeFillMode,
): Partial<ShapeStyle> {
	const leaveBackground: Partial<ShapeStyle> = style?.useBackgroundFill
		? { useBackgroundFill: false }
		: {};
	const color = isUsableFillColor(style?.fillColor) ? {} : { fillColor: DEFAULT_FILL_COLOR };
	switch (mode) {
		case 'background':
			// The shape paints the slide background: its own fill is not drawn
			// and is not saved (`useBgFill`); the canvas paints the stage's
			// published slide background (`slide-background-fill.ts`).
			return { useBackgroundFill: true, fillMode: 'none', fillColor: 'transparent' };
		case 'none':
			return { ...leaveBackground, fillMode: 'none', fillColor: 'transparent' };
		case 'image':
			return {
				...leaveBackground,
				fillMode: 'image',
				...pictureFillModeChange(style, style?.fillImageMode === 'tile' ? 'tile' : 'stretch'),
			};
		case 'gradient':
			return {
				...leaveBackground,
				fillMode: 'gradient',
				fillGradientType: style?.fillGradientType || 'linear',
				fillGradientAngle: style?.fillGradientAngle ?? 90,
				fillGradientStops: shapeFillStopsOf(style),
			};
		case 'pattern':
			return {
				...leaveBackground,
				...color,
				fillMode: 'pattern',
				fillPatternPreset: style?.fillPatternPreset || DEFAULT_PATTERN_PRESET,
				fillPatternBackgroundColor: style?.fillPatternBackgroundColor || DEFAULT_PATTERN_BACKGROUND,
			};
		default:
			return { ...leaveBackground, ...color, fillMode: 'solid' };
	}
}

const modeIs =
	(...modes: ShapeFillMode[]) =>
	(style: ShapeFillTarget): boolean =>
		modes.includes(shapeFillModeOf(style));

/** The fill select (untitled: each pane heads it). */
export const SHAPE_FILL_MODE_SECTION: ShapeFillSection = {
	id: 'fillMode',
	fields: [
		{
			id: 'fillMode',
			kind: 'select',
			labelKey: 'pptx.table.fillMode',
			wide: true,
			testId: 'fill-mode',
			options: SHAPE_FILL_MODE_OPTIONS,
			read: shapeFillModeOf,
			write: (style, value) => shapeFillModeChange(style, String(value) as ShapeFillMode),
		},
	],
};

/** The transparency of a filled shape. */
const FILL_OPACITY_FIELD: ShapeFillField = {
	id: 'fillOpacity',
	kind: 'percent',
	labelKey: 'pptx.strokeEffects.fillOpacity',
	unit: '%',
	wide: true,
	testId: 'fill-opacity',
	visibleWhen: modeIs('solid', 'gradient', 'image', 'pattern'),
	read: (style) => (style?.fillOpacity ?? 1) * 100,
	write: (_style, value) => ({ fillOpacity: Number(value) / 100 }),
};

/** The linear gradient's angle. */
const GRADIENT_ANGLE_FIELD: ShapeFillField = {
	id: 'fillGradientAngle',
	kind: 'angle',
	labelKey: 'pptx.fillAdvanced.gradientAngle',
	unit: '°',
	step: 1,
	decimals: 0,
	wide: true,
	testId: 'fill-gradient-angle',
	visibleWhen: (style) =>
		shapeFillModeOf(style) === 'gradient' && (style?.fillGradientType || 'linear') === 'linear',
	read: (style) => style?.fillGradientAngle ?? 90,
	write: (_style, value) => ({ fillMode: 'gradient', fillGradientAngle: Number(value) }),
};

/**
 * The plain fields of the chosen fill kind, drawn after a binding's solid
 * colour picker and before the gradient stops: transparency; for a gradient
 * the Preset gradients gallery (with a deck theme), Type, Direction and
 * Angle; for a picture its tiling or stretch offsets. `themeColorMap` is the
 * deck's resolved theme colours, which the presets are built from.
 */
export function shapeFillOptionsSection(
	themeColorMap?: Readonly<Record<string, string>>,
): ShapeFillSection {
	const preset = shapeGradientPresetField(themeColorMap);
	return {
		id: 'fillOptions',
		fields: [
			FILL_OPACITY_FIELD,
			...(preset ? [preset] : []),
			SHAPE_GRADIENT_KIND_FIELD,
			SHAPE_GRADIENT_DIRECTION_FIELD,
			GRADIENT_ANGLE_FIELD,
			...SHAPE_PICTURE_FILL_FIELDS,
		],
	};
}

/** {@link shapeFillOptionsSection} as a section list, what a generic renderer takes. */
export function shapeFillOptionsSections(
	themeColorMap?: Readonly<Record<string, string>>,
): readonly ShapeFillSection[] {
	return [shapeFillOptionsSection(themeColorMap)];
}

/** The fill kind's plain fields without a deck theme (no Preset gradients gallery). */
export const SHAPE_FILL_OPTIONS_SECTION: ShapeFillSection = shapeFillOptionsSection();

/** The fill select as a section list, what a generic renderer takes. */
export const SHAPE_FILL_MODE_SECTIONS: readonly ShapeFillSection[] = [SHAPE_FILL_MODE_SECTION];
/** The fill kind's plain fields as a section list. */
export const SHAPE_FILL_OPTIONS_SECTIONS: readonly ShapeFillSection[] = [
	SHAPE_FILL_OPTIONS_SECTION,
];
