// Paints for worksheet shapes: DrawingML colours resolved against the workbook theme, the fill
// (solid, linear and path gradients, preset patterns, pictures, or the colour an `xdr:style`
// reference names) and the outline. Gradients, pattern tiles and picture layout are the shared
// drawingml and chart painters' (`gradient-definition`, `preset-pattern-tile`, `chart-picture-paint`).
import { shapeColor } from './shape-color';
import { capCompensatedDashArray, dashPatternUnits } from '../../drawingml/dash-pattern';
import {
	resolveThemeEffectStyle,
	resolveThemeFillStyle,
	resolveThemeLineStyle,
} from '../../drawingml/format-scheme';
import { officeFormatScheme } from '../office-format-scheme';
import { escapeAttr } from '../write/xml-out';
import type { DrawingFill } from '../../drawingml/types';
import type { ThemePalette } from '../model';
import type { ShapeNode } from '../model-shapes';
import { shapeGradientPaint } from './shape-gradient';
import { shapePicturePaint } from './shape-picture-fill';
import { getPatternTile } from '../../drawingml/preset-pattern-tile';

export const EMU_PER_PX = 9525;
export { shapeColor, shapeResolvedColor } from './shape-color';

export interface ShapePaint {
	/** `none`, a CSS colour or `url(#id)` into `defs`. */
	fill: string;
	defs: string;
	/**
	 * Fill artwork in the shape's own box (0 0 to width height) that the painter clips to the
	 * outline and draws under it, with `fill` none: rect and shape path gradients and picture
	 * fills, kept free of pattern paint so the PDF writer draws them too.
	 */
	inline?: string;
}

/** Resolves a picture fill's part to a URL and, when known, its pixel size. */
export type ShapePictureSource = (
	partName: string,
	contentType: string,
) => { href: string; width?: number; height?: number } | undefined;

/** What a shape fill needs besides the fill itself. */
export interface ShapeFillContext {
	theme?: ThemePalette | undefined;
	calcPrint?: boolean | undefined;
	/** The shape's box in drawing pixels. */
	width: number;
	height: number;
	/** Pixels per pixel at 100%, for pattern tiles and picture tiles. */
	scale?: number | undefined;
	/** The outline (box coordinates), for `path="shape"` gradients. */
	outline?: string | undefined;
	picture?: ShapePictureSource | undefined;
}

/** A preset pattern as a tile the PDF writer can paint (`data-office-pattern`). */
function patternPaint(
	id: string,
	fill: Extract<DrawingFill, { kind: 'pattern' }>,
	ctx: ShapeFillContext,
): ShapePaint {
	const foreground = shapeColor(fill.foreground, ctx.theme, ctx.calcPrint) ?? '#000000';
	const background = shapeColor(fill.background, ctx.theme, ctx.calcPrint) ?? '#ffffff';
	const tile = getPatternTile(fill.preset, foreground, background);
	if (!tile) return { fill: foreground, defs: '' };
	const scale = ctx.scale ?? 1;
	const transform =
		scale === 1 ? '' : ` patternTransform="scale(${Math.round(scale * 1000) / 1000})"`;
	return {
		fill: `url(#${id})`,
		defs: `<pattern id="${escapeAttr(id)}" width="${tile.w}" height="${tile.h}" patternUnits="userSpaceOnUse"${transform} data-office-pattern="">${tile.inner}</pattern>`,
	};
}

/**
 * The fill of a shape: its own `spPr` fill, else the style's `fillRef` fill (index 0 means no
 * fill, as for a text box), else none.
 */
export function shapeFill(node: ShapeNode, id: string, ctx: ShapeFillContext): ShapePaint {
	const { theme, calcPrint } = ctx;
	const ref = node.style?.fill;
	const fill =
		node.fill ??
		(ref && resolveThemeFillStyle(theme?.formatScheme ?? officeFormatScheme(), ref.idx, ref.color));
	if (fill?.kind === 'none') return { fill: 'none', defs: '' };
	if (fill?.kind === 'solid')
		return { fill: shapeColor(fill.color, theme, calcPrint) ?? 'none', defs: '' };
	if (fill?.kind === 'gradient' && fill.stops.length >= 2)
		return shapeGradientPaint(id, fill, ctx, node.paths ? 'custom' : node.geometry);
	if (fill?.kind === 'gradient' && fill.stops[0])
		return { fill: shapeColor(fill.stops[0].color, theme, calcPrint) ?? 'none', defs: '' };
	if (fill?.kind === 'pattern') return patternPaint(id, fill, ctx);
	if (fill?.kind === 'picture') return shapePicturePaint(id, node.fillPicture, fill, ctx);
	if (fill) return { fill: 'none', defs: '' };
	return {
		fill: ref && ref.idx > 0 ? (shapeColor(ref.color, theme, calcPrint) ?? 'none') : 'none',
		defs: '',
	};
}

export interface ShapeStroke {
	stroke: string;
	/** Width in pixels at the drawing scale. */
	width: number;
	dash?: string;
}

/** The outline: its own `a:ln`, else the style's `lnRef` colour (index 0 means no line). */
export function shapeStroke(
	node: Pick<ShapeNode, 'line' | 'style'>,
	scale: number,
	theme?: ThemePalette,
	calcPrint = false,
): ShapeStroke {
	const ref = node.style?.line;
	const inherited =
		ref && resolveThemeLineStyle(theme?.formatScheme ?? officeFormatScheme(), ref.idx, ref.color);
	const line = { ...inherited, ...node.line };
	let stroke = 'none';
	if (line?.fill?.kind === 'solid')
		stroke = shapeColor(line.fill.color, theme, calcPrint) ?? 'none';
	else if (line?.fill?.kind === 'gradient' && line.fill.stops[0])
		stroke = shapeColor(line.fill.stops[0].color, theme, calcPrint) ?? 'none';
	else if (!line?.fill && ref && ref.idx > 0)
		stroke = shapeColor(ref.color, theme, calcPrint) ?? 'none';
	const emu = line.widthEmu ?? 12700;
	// A hundredth of a millimeter is 360 EMUs on Calc's drawing device.
	const width = calcPrint
		? (Math.max(1, Math.round((emu * scale) / 360)) * 360) / EMU_PER_PX
		: Math.max(0.5, (emu / EMU_PER_PX) * scale);
	const dash = dashPatternUnits(line?.dash);
	return {
		stroke,
		width,
		...(dash ? { dash: capCompensatedDashArray(dash, width) } : {}),
	};
}

/** The effects a shape draws: its own `a:effectLst`, else its style's `effectRef` effects. */
export function shapeEffects(
	node: Pick<ShapeNode, 'shadow' | 'effects' | 'style' | 'hasExplicitEffects'>,
	theme?: ThemePalette,
) {
	const ref = node.style?.effect;
	if (node.effects || node.shadow || node.hasExplicitEffects || !ref)
		return node.effects ?? (node.shadow ? [node.shadow] : []);
	return (
		resolveThemeEffectStyle(theme?.formatScheme ?? officeFormatScheme(), ref.idx, ref.color)
			?.effects ?? []
	);
}

/** The outer shadow of a shape or picture (a picture's `effects` are its colour adjustments). */
export function shapeShadow(
	node: Pick<ShapeNode, 'shadow' | 'style' | 'hasExplicitEffects'>,
	theme?: ThemePalette,
) {
	if (node.shadow || node.hasExplicitEffects || !node.style?.effect) return node.shadow;
	const outer = shapeEffects({ style: node.style }, theme).find(
		(effect) => effect.kind === 'outerShadow',
	);
	return outer?.kind === 'outerShadow' ? outer : undefined;
}
