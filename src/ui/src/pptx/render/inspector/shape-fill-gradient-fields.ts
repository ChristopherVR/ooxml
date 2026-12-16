/**
 * The gradient fields of the Fill section beyond the stop list: the Preset
 * gradients gallery (theme-coloured), the gradient Type (Linear, Radial,
 * Rectangular, Path) and the Direction gallery, as field descriptors the
 * bindings' generic renderers draw. Galleries carry their swatch as a CSS
 * `previewBackground` built by the canvas's own gradient painter.
 *
 * @module render/inspector/shape-fill-gradient-fields
 */
import {
	RECT_GRADIENT_DIRECTIONS,
	rectGradientDirection,
	rectGradientFocus,
	rectGradientTileRect,
	THEME_GRADIENT_PRESETS,
	themeGradientPreset,
	gradientFocusFillToRect,
	type RectGradientDirection,
} from 'ooxml-core/drawingml';
import type { PptxThemeColorRef, ShapeStyle } from 'ooxml-core/pptx';
import { resolveThemeColorRef } from 'ooxml-core/pptx';

import { buildGradientCss } from '../fill-style';
import { THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS } from '../theme-color-swatches';
import type { InspectorFieldDescriptor, InspectorFieldOption } from './inspector-field-model';
import type { ShapeFillTarget } from './shape-fill-fields';
import { shapeFillStopsOf } from './shape-fill-stops';

type GradientField = InspectorFieldDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;
type ThemeColorMap = Readonly<Record<string, string>>;

/** The gradient kinds of the Type select. */
export type ShapeGradientKind = 'linear' | 'radial' | 'rectangular' | 'path';

const PATH_OF: Record<Exclude<ShapeGradientKind, 'linear'>, 'circle' | 'rect' | 'shape'> = {
	radial: 'circle',
	rectangular: 'rect',
	path: 'shape',
};

export const SHAPE_GRADIENT_KIND_OPTIONS: readonly InspectorFieldOption[] = [
	{ value: 'linear', labelKey: 'pptx.gradient.linear' },
	{ value: 'radial', labelKey: 'pptx.gradient.radial' },
	{ value: 'rectangular', labelKey: 'pptx.gradient.rectangular' },
	{ value: 'path', labelKey: 'pptx.gradient.path' },
];

/** The gradient kind `style` paints. */
export function shapeGradientKindOf(style: ShapeFillTarget): ShapeGradientKind {
	if ((style?.fillGradientType || 'linear') === 'linear') {
		return 'linear';
	}
	const path = style?.fillGradientPathType;
	return path === 'rect' ? 'rectangular' : path === 'shape' ? 'path' : 'radial';
}

/** The focus rectangle a path gradient keeps when its kind changes (centre by default). */
function focusRectOf(style: ShapeFillTarget): NonNullable<ShapeStyle['fillGradientFillToRect']> {
	if (style?.fillGradientFillToRect) {
		return style.fillGradientFillToRect;
	}
	const focal = style?.fillGradientFocalPoint;
	return focal ? gradientFocusFillToRect(focal) : rectGradientFocus('center');
}

/** The style change that makes the gradient of `style` a `kind` gradient. */
export function shapeGradientKindChange(
	style: ShapeFillTarget,
	kind: ShapeGradientKind,
): Partial<ShapeStyle> {
	if (kind === 'linear') {
		return {
			fillMode: 'gradient',
			fillGradientType: 'linear',
			fillGradientAngle: style?.fillGradientAngle ?? 90,
		};
	}
	return {
		fillMode: 'gradient',
		fillGradientType: 'radial',
		fillGradientPathType: PATH_OF[kind],
		fillGradientFillToRect: focusRectOf(style),
	};
}

/** The linear directions, in the gallery's order, with their `a:lin` angle. */
const LINEAR_DIRECTIONS: ReadonlyArray<readonly [number, string]> = [
	[45, 'pptx.gradientDirection.linearDiagonalTopLeft'],
	[90, 'pptx.gradientDirection.linearDown'],
	[135, 'pptx.gradientDirection.linearDiagonalTopRight'],
	[0, 'pptx.gradientDirection.linearRight'],
	[180, 'pptx.gradientDirection.linearLeft'],
	[315, 'pptx.gradientDirection.linearDiagonalBottomLeft'],
	[270, 'pptx.gradientDirection.linearUp'],
	[225, 'pptx.gradientDirection.linearDiagonalBottomRight'],
];

const FOCUS_LABEL_KEYS: Record<RectGradientDirection, string> = {
	center: 'pptx.gradientDirection.fromCenter',
	'top-left': 'pptx.gradientDirection.fromTopLeft',
	'top-right': 'pptx.gradientDirection.fromTopRight',
	'bottom-left': 'pptx.gradientDirection.fromBottomLeft',
	'bottom-right': 'pptx.gradientDirection.fromBottomRight',
};

/** A swatch of `style` as the canvas would paint it, for a gallery tile. */
function swatch(style: ShapeStyle): string | undefined {
	const css = buildGradientCss(style, { width: 40, height: 40, rectangular: true });
	if (!css) {
		return undefined;
	}
	// The rectangular path paint is an SVG image: stretch it over the tile.
	return css.startsWith('url(') ? `${css} center / 100% 100% no-repeat` : css;
}

function withPreview(option: InspectorFieldOption, css: string | undefined): InspectorFieldOption {
	return css ? { ...option, previewBackground: css } : option;
}

/** The Direction gallery's choices for the gradient of `style`. */
export function shapeGradientDirectionOptions(style: ShapeFillTarget): InspectorFieldOption[] {
	const base: ShapeStyle = {
		...style,
		fillMode: 'gradient',
		fillGradientStops: shapeFillStopsOf(style),
	};
	const kind = shapeGradientKindOf(style);
	if (kind === 'linear') {
		return LINEAR_DIRECTIONS.map(([angle, labelKey]) =>
			withPreview(
				{ value: `angle:${angle}`, labelKey },
				swatch({ ...base, fillGradientType: 'linear', fillGradientAngle: angle }),
			),
		);
	}
	if (kind === 'path') {
		return [];
	}
	return RECT_GRADIENT_DIRECTIONS.map(({ id }) =>
		withPreview(
			{ value: `focus:${id}`, labelKey: FOCUS_LABEL_KEYS[id] },
			swatch({
				...base,
				fillGradientType: 'radial',
				fillGradientPathType: PATH_OF[kind],
				fillGradientFillToRect: rectGradientFocus(id),
				fillGradientTileRect: rectGradientTileRect(id),
			}),
		),
	);
}

/** The Direction gallery's current choice ('' when the gradient matches none). */
export function shapeGradientDirectionOf(style: ShapeFillTarget): string {
	if (shapeGradientKindOf(style) === 'linear') {
		const angle = Math.round(style?.fillGradientAngle ?? 90);
		return LINEAR_DIRECTIONS.some(([value]) => value === angle) ? `angle:${angle}` : '';
	}
	const direction = rectGradientDirection(focusRectOf(style));
	return direction ? `focus:${direction}` : '';
}

/** The style change a Direction gallery choice makes. */
export function shapeGradientDirectionChange(value: string): Partial<ShapeStyle> {
	const [kind, id] = value.split(':');
	if (kind === 'angle' && Number.isFinite(Number(id))) {
		return { fillMode: 'gradient', fillGradientAngle: Number(id) };
	}
	const direction = RECT_GRADIENT_DIRECTIONS.find((entry) => entry.id === id)?.id;
	if (kind !== 'focus' || !direction) {
		return {};
	}
	return {
		fillMode: 'gradient',
		fillGradientFillToRect: rectGradientFocus(direction),
		fillGradientFocalPoint: undefined,
		fillGradientTileRect: rectGradientTileRect(direction),
	};
}

/**
 * The style change that applies preset `id`, its stops resolved against the
 * deck's theme colours; `{}` for an unknown id or a theme without the accent.
 */
export function shapeGradientPresetChange(
	id: string,
	themeColorMap: ThemeColorMap | undefined,
): Partial<ShapeStyle> {
	const preset = themeGradientPreset(id);
	if (!preset) {
		return {};
	}
	const stops: NonNullable<ShapeStyle['fillGradientStops']> = [];
	for (const stop of preset.stops) {
		const ref: PptxThemeColorRef = { scheme: preset.accent };
		if (stop.lumMod !== undefined) ref.lumMod = stop.lumMod;
		if (stop.lumOff !== undefined) ref.lumOff = stop.lumOff;
		const color = resolveThemeColorRef(ref, themeColorMap);
		if (!color) {
			return {};
		}
		stops.push({ color, position: stop.position * 100, opacity: 1, colorRef: ref });
	}
	const { geometry } = preset;
	if (geometry.type === 'linear') {
		return {
			fillMode: 'gradient',
			fillGradientType: 'linear',
			fillGradientAngle: geometry.angle,
			fillGradientStops: stops,
			fillGradientTileRect: rectGradientTileRect('center'),
		};
	}
	return {
		fillMode: 'gradient',
		fillGradientType: 'radial',
		fillGradientPathType: geometry.type,
		fillGradientFillToRect: gradientFocusFillToRect(geometry.focus),
		fillGradientFocalPoint: undefined,
		fillGradientTileRect: rectGradientTileRect(geometry.direction ?? 'center'),
		fillGradientStops: stops,
	};
}

const PRESET_LABEL_KEYS: Record<string, string> = {
	light: 'pptx.gradientPreset.light',
	topSpotlight: 'pptx.gradientPreset.topSpotlight',
	medium: 'pptx.gradientPreset.medium',
	bottomSpotlight: 'pptx.gradientPreset.bottomSpotlight',
	radial: 'pptx.gradientPreset.radial',
};

/** The Preset gradients gallery's choices for a deck theme (none without one). */
export function shapeGradientPresetOptions(
	themeColorMap: ThemeColorMap | undefined,
): InspectorFieldOption[] {
	if (!themeColorMap) {
		return [];
	}
	const options: InspectorFieldOption[] = [];
	for (const preset of THEME_GRADIENT_PRESETS) {
		const change = shapeGradientPresetChange(preset.id, themeColorMap);
		if (!change.fillGradientStops) {
			continue;
		}
		options.push(
			withPreview(
				{
					value: preset.id,
					labelKey: PRESET_LABEL_KEYS[preset.kind] ?? 'pptx.gradientPreset.light',
					labelArgs: {
						color: THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS[preset.accent] ?? preset.accent,
					},
				},
				swatch({ ...change, fillMode: 'gradient' } as ShapeStyle),
			),
		);
	}
	return options;
}

const isGradient = (style: ShapeFillTarget): boolean =>
	style?.fillMode === 'gradient' && !style.useBackgroundFill;

/** The Preset gradients gallery for a deck theme; `undefined` without a theme. */
export function shapeGradientPresetField(
	themeColorMap: ThemeColorMap | undefined,
): GradientField | undefined {
	const options = shapeGradientPresetOptions(themeColorMap);
	if (options.length === 0) {
		return undefined;
	}
	return {
		id: 'fillGradientPreset',
		kind: 'gallery',
		labelKey: 'pptx.fillAdvanced.presetGradients',
		wide: true,
		testId: 'fill-gradient-presets',
		options,
		visibleWhen: isGradient,
		read: () => '',
		write: (_style, value) => shapeGradientPresetChange(String(value), themeColorMap),
	};
}

/** The gradient Type select. */
export const SHAPE_GRADIENT_KIND_FIELD: GradientField = {
	id: 'fillGradientType',
	kind: 'select',
	labelKey: 'pptx.fillAdvanced.gradientType',
	wide: true,
	testId: 'fill-gradient-type',
	options: SHAPE_GRADIENT_KIND_OPTIONS,
	visibleWhen: isGradient,
	read: shapeGradientKindOf,
	write: (style, value) => shapeGradientKindChange(style, String(value) as ShapeGradientKind),
};

/** The Direction gallery (linear, radial and rectangular gradients). */
export const SHAPE_GRADIENT_DIRECTION_FIELD: GradientField = {
	id: 'fillGradientDirection',
	kind: 'gallery',
	labelKey: 'pptx.fillAdvanced.direction',
	wide: true,
	testId: 'fill-gradient-direction',
	optionsOf: shapeGradientDirectionOptions,
	visibleWhen: (style) => isGradient(style) && shapeGradientKindOf(style) !== 'path',
	read: shapeGradientDirectionOf,
	write: (_style, value) => shapeGradientDirectionChange(String(value)),
};
