/**
 * Table Design > Shading > Gradient: PowerPoint's Light and Dark Variations of the cell's colour in
 * every direction of the Format pane's Direction gallery.
 *
 * The stops are the ones PowerPoint 16 build 20625 writes for its own gallery, measured by picking
 * its tiles and reading the saved file: at 0, 50 and 100 percent, the colour (with its `lumMod` and
 * `lumOff`) plus `a:tint` 66/44.5/23.5% and `a:satMod` 160% (light), or `a:shade` 30/67.5/100% and
 * `a:satMod` 115% (dark). A corner direction also writes PowerPoint's `a:tileRect`. A theme colour
 * stays `a:schemeClr`.
 *
 * @module render/ribbon-galleries/table-shading-gradients
 */
import type { PptxTableCellStyle, XmlObject } from 'ooxml-core/pptx';
import {
	applyDrawingColorTransforms,
	resolveThemeColorRef,
	themeColorRefToXml,
} from 'ooxml-core/pptx';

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
const POSITIONS = [0, 50, 100] as const;

const VARIATIONS = {
	light: {
		titleKey: 'lightVariations',
		title: 'Light Variations',
		transform: 'a:tint',
		values: [66000, 44500, 23500],
		satMod: 160000,
	},
	dark: {
		titleKey: 'darkVariations',
		title: 'Dark Variations',
		transform: 'a:shade',
		values: [30000, 67500, 100000],
		satMod: 115000,
	},
} as const;
type Variation = keyof typeof VARIATIONS;

/** The colour the variations are made of, as the colour element they add their transforms to. */
interface BaseColour {
	tag: 'a:srgbClr' | 'a:schemeClr';
	node: XmlObject;
	/** The colour of the theme slot or sRGB value, before the node's own transforms. */
	slot: string;
}
type Stops = NonNullable<PptxTableCellStyle['gradientFillStops']>;

interface Direction {
	value: string;
	labelKey: string;
	fill: Partial<PptxTableCellStyle>;
}

const slotColour = (scheme: string, ctx: RibbonGalleryContext): string | undefined => {
	const hex = resolveThemeColorRef({ scheme: scheme as never }, ctx.themeColorMap);
	return hex && HEX.test(hex) ? hex.toLowerCase() : undefined;
};

const srgb = (hex: string): BaseColour => ({
	tag: 'a:srgbClr',
	node: { '@_val': hex.slice(1).toUpperCase() },
	slot: hex.toLowerCase(),
});

/** `colorXml` as a base colour, without the variation transforms an earlier pick added to it. */
function baseFromXml(
	colorXml: XmlObject | undefined,
	ctx: RibbonGalleryContext,
): BaseColour | undefined {
	for (const tag of ['a:schemeClr', 'a:srgbClr'] as const) {
		const source = colorXml?.[tag] as XmlObject | undefined;
		if (!source) continue;
		const node: XmlObject = { ...source };
		const satMod = (node['a:satMod'] as XmlObject | undefined)?.['@_val'];
		if (Object.values(VARIATIONS).some((v) => String(v.satMod) === String(satMod))) {
			delete node['a:satMod'];
			delete node['a:tint'];
			delete node['a:shade'];
		}
		const value = String(node['@_val']);
		const slot = tag === 'a:schemeClr' ? slotColour(value, ctx) : `#${value.toLowerCase()}`;
		return slot && HEX.test(slot) ? { tag, node, slot } : undefined;
	}
	return undefined;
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
		const ref = stop ? stop.colorRef : style?.backgroundColorRef;
		if (ref && slotColour(ref.scheme, ctx)) {
			return baseFromXml({ 'a:schemeClr': themeColorRefToXml(ref) }, ctx);
		}
		const raw = stop ? stop.originalColorXml : style?.backgroundColorXml;
		return baseFromXml(raw, ctx) ?? srgb(hex);
	}
	const accent = slotColour('accent1', ctx);
	return accent ? { tag: 'a:schemeClr', node: { '@_val': 'accent1' }, slot: accent } : undefined;
}

function variationStops({ tag, node, slot }: BaseColour, variation: Variation): Stops {
	const { transform, values, satMod } = VARIATIONS[variation];
	return values.map((value, index) => {
		const next: XmlObject = { ...node };
		next[transform] = { '@_val': String(value) };
		next['a:satMod'] = { '@_val': String(satMod) };
		const originalColorXml: XmlObject = {};
		originalColorXml[tag] = next;
		return {
			color: applyDrawingColorTransforms(slot, next).toLowerCase(),
			position: POSITIONS[index] ?? 0,
			originalColorXml,
		};
	});
}

/** PowerPoint's `a:tileRect` of a corner direction: the far side of the focus, one box further. */
function cornerTileRect(focus: { l: number; t: number; r: number; b: number }) {
	const corner = (focus.l === 1 || focus.r === 1) && (focus.t === 1 || focus.b === 1);
	return corner
		? {
				l: focus.r === 1 ? -1 : 0,
				t: focus.b === 1 ? -1 : 0,
				r: focus.l === 1 ? -1 : 0,
				b: focus.t === 1 ? -1 : 0,
			}
		: undefined;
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
			const focus = change.fillGradientFillToRect;
			return {
				value: String(value),
				labelKey: labelKey ?? '',
				fill:
					type === 'linear'
						? { gradientFillType: type, gradientFillAngle: change.fillGradientAngle }
						: {
								gradientFillType: type,
								gradientFillPathType: 'circle' as const,
								gradientFillFillToRect: focus,
								gradientFillTileRect: focus && cornerTileRect(focus),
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
	tableCellGradientPatch(
		{},
		{ fillMode: 'gradient', gradientFillStops: stops, gradientFillTileRect: undefined, ...fill },
	);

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
		const stops = variationStops(base, variation);
		return {
			id: `gradient-${variation}`,
			titleKey: `pptx.gallery.tableDesign.shading.${titleKey}`,
			title,
			columns: 7,
			tileWidth: TILE,
			tileHeight: TILE,
			items: directions().map(({ value, labelKey, fill }): RibbonGalleryItem => {
				const paintId = `shading-${variation}-${value.replace(':', '-')}-${base.slot.slice(1)}`;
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
	return cellFill(variationStops(base, variation as Variation), direction.fill);
}
