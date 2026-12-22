/**
 * Table Design > Shading > Gradient: light and dark variations of the cell's colour in every
 * direction of the Format pane's Direction gallery. The first stop is the colour itself, so a
 * second pick starts from the same colour. A theme colour keeps its scheme reference in every
 * stop. How light and dark the other stops are is our own choice, not a measured copy of
 * PowerPoint's gallery.
 *
 * @module render/ribbon-galleries/table-shading-gradients
 */
import type { PptxTableCellStyle, PptxThemeColorRef } from 'ooxml-core/pptx';
import { resolveThemeColorRef } from 'ooxml-core/pptx';

import {
	shapeGradientDirectionChange,
	shapeGradientDirectionOptions,
} from '../inspector/shape-fill-gradient-fields';
import { tableCellGradientPatch } from '../table-cell-gradient';
import type {
	RibbonGalleryContext,
	RibbonGalleryItem,
	RibbonGallerySection,
} from './gallery-types';

const TILE = 24;
const HEX = /^#[0-9a-f]{6}$/iu;

/** What stays of the colour in each stop; the rest is white or black. */
const VARIATIONS = {
	light: { titleKey: 'lightVariations', title: 'Light Variations', keep: [1, 0.5, 0.2] },
	dark: { titleKey: 'darkVariations', title: 'Dark Variations', keep: [1, 0.75, 0.5] },
} as const;
type Variation = keyof typeof VARIATIONS;

interface BaseColour {
	hex: string;
	ref?: PptxThemeColorRef | undefined;
}
type Stops = NonNullable<PptxTableCellStyle['gradientFillStops']>;

interface Direction {
	value: string;
	labelKey: string;
	fill: Partial<PptxTableCellStyle>;
}

/** The colour the variations are made of: the cell's own, or the theme's first accent. */
function baseColour(
	style: PptxTableCellStyle | undefined,
	ctx: RibbonGalleryContext,
): BaseColour | undefined {
	const mode = style?.fillMode ?? 'solid';
	const stop = mode === 'gradient' ? style?.gradientFillStops?.[0] : undefined;
	const hex = stop?.color ?? (mode === 'solid' ? style?.backgroundColor : undefined);
	if (hex && HEX.test(hex)) {
		return { hex: hex.toLowerCase(), ref: stop ? stop.colorRef : style?.backgroundColorRef };
	}
	const ref: PptxThemeColorRef = { scheme: 'accent1' };
	const accent = resolveThemeColorRef(ref, ctx.themeColorMap);
	return accent && HEX.test(accent) ? { hex: accent.toLowerCase(), ref } : undefined;
}

const rounded = (value: number): number => Math.round(value * 1e5) / 1e5;

function variationStops(
	{ hex, ref }: BaseColour,
	variation: Variation,
	ctx: RibbonGalleryContext,
): Stops {
	const known = ref && ref.tint === undefined && ref.shade === undefined ? ref : undefined;
	// A colour outside the theme is varied the same way, as the only colour of a map of its own.
	const map = known ? ctx.themeColorMap : { accent1: hex };
	return VARIATIONS[variation].keep.map((keep, index) => {
		const next: PptxThemeColorRef = { ...(known ?? { scheme: 'accent1' }) };
		if (keep < 1) {
			const lumOff = (next.lumOff ?? 0) * keep + (variation === 'light' ? 1 - keep : 0);
			next.lumMod = rounded((next.lumMod ?? 1) * keep);
			if (lumOff > 0) next.lumOff = rounded(lumOff);
		}
		const color = keep < 1 ? (resolveThemeColorRef(next, map) ?? hex) : hex;
		return { color, position: index * 50, ...(known && { colorRef: next }) };
	});
}

/** The linear and radial directions, as the cell fill that points a gradient that way. */
function directions(): Direction[] {
	return (['linear', 'radial'] as const).flatMap((type) =>
		shapeGradientDirectionOptions({
			fillMode: 'gradient',
			fillGradientType: type,
			fillGradientPathType: type === 'radial' ? 'circle' : undefined,
		}).map(({ value, labelKey }) => {
			const change = shapeGradientDirectionChange(String(value));
			return {
				value: String(value),
				labelKey: labelKey ?? '',
				fill:
					type === 'linear'
						? { gradientFillType: type, gradientFillAngle: change.fillGradientAngle }
						: {
								gradientFillType: type,
								gradientFillPathType: 'circle',
								gradientFillFillToRect: change.fillGradientFillToRect,
							},
			};
		}),
	);
}

function tile(id: string, stops: Stops, fill: Direction['fill']): string {
	const marks = stops
		.map(({ color, position }) => `<stop offset="${position}%" stop-color="${color}"/>`)
		.join('');
	const focus = fill.gradientFillFillToRect;
	const angle = ((fill.gradientFillAngle ?? 90) * Math.PI) / 180;
	const x = Math.cos(angle) / 2;
	const y = Math.sin(angle) / 2;
	const paint = focus
		? `<radialGradient id="${id}" cx="${focus.l}" cy="${focus.t}" r="1">${marks}</radialGradient>`
		: `<linearGradient id="${id}" x1="${0.5 - x}" y1="${0.5 - y}" x2="${0.5 + x}" y2="${0.5 + y}">${marks}</linearGradient>`;
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${TILE}" height="${TILE}" viewBox="0 0 24 24" role="img" aria-hidden="true"><defs>${paint}</defs><rect x="0.5" y="0.5" width="23" height="23" fill="url(#${id})" stroke="currentColor" stroke-opacity="0.35"/></svg>`;
}

const cellFill = (stops: Stops, fill: Direction['fill']): Partial<PptxTableCellStyle> =>
	tableCellGradientPatch({}, { fillMode: 'gradient', gradientFillStops: stops, ...fill });

/** What tells one fill of this gallery from another. */
function fillKey(style: Partial<PptxTableCellStyle>): string {
	const focus = style.gradientFillFillToRect;
	return JSON.stringify([
		style.gradientFillStops?.map(({ color, position }) => [
			color.toLowerCase(),
			Math.round(position),
		]),
		style.gradientFillType === 'radial'
			? [focus?.l, focus?.t]
			: Math.round(style.gradientFillAngle ?? 90),
	]);
}

/** Light Variations and Dark Variations; none without a colour to vary. */
export function shadingGradientSections(
	style: PptxTableCellStyle | undefined,
	ctx: RibbonGalleryContext,
): RibbonGallerySection[] {
	const base = baseColour(style, ctx);
	if (!base) return [];
	const current = style?.fillMode === 'gradient' ? fillKey(style) : undefined;
	return (Object.keys(VARIATIONS) as Variation[]).map((variation) => {
		const { titleKey, title } = VARIATIONS[variation];
		const stops = variationStops(base, variation, ctx);
		return {
			id: `gradient-${variation}`,
			titleKey: `pptx.gallery.tableDesign.shading.${titleKey}`,
			title,
			columns: 7,
			tileWidth: TILE,
			tileHeight: TILE,
			items: directions().map(({ value, labelKey, fill }): RibbonGalleryItem => {
				const paintId = `shading-${variation}-${value.replace(':', '-')}-${base.hex.slice(1)}`;
				return {
					id: `gradient-${variation}-${value}`,
					labelKey,
					label: labelKey.slice(labelKey.lastIndexOf('.') + 1),
					previewSvg: tile(paintId, stops, fill),
					applied: current === fillKey({ ...fill, gradientFillStops: stops }),
				};
			}),
		};
	});
}

/** The cell fill of a picked gradient tile; `undefined` for another id. */
export function shadingGradientFill(
	itemId: string,
	style: PptxTableCellStyle | undefined,
	ctx: RibbonGalleryContext,
): Partial<PptxTableCellStyle> | undefined {
	const [, variation, value] = /^gradient-(light|dark)-(.+)$/u.exec(itemId) ?? [];
	const base = variation ? baseColour(style, ctx) : undefined;
	const direction = directions().find((entry) => entry.value === value);
	if (!base || !direction) return undefined;
	return cellFill(variationStops(base, variation as Variation, ctx), direction.fill);
}
