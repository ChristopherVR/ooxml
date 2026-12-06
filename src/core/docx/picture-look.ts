// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture's border and outline shape (`pic:spPr/a:ln` and `a:prstGeom`), read with the shared
// DrawingML readers. Word draws a picture's border outside its edges: the stroke is centred half a
// line width outside the picture (Word 16 PDF of a 3 pt border: the stroke rectangle is 1.5 pt
// outside the image box), and `wp:effectExtent` reserves the whole width.
import { parseDrawingGeometry, parseDrawingLine, resolveDrawingColor } from '../drawingml/index';
import type { DrawingColor, DrawingLine } from '../drawingml/index';
import type { DrawingReflection } from '../drawingml/effect-model';
import { pictureEffectBakeSpec, type BakedEffectSpec } from '../drawingml/picture-bake';
import { capCompensatedDashArray, dashPatternUnits } from '../drawingml/dash-pattern';
import { lookupPresetShape } from '../geometry/preset-shape-evaluator';
import { diagramColorTheme } from './diagram-theme';
import type { InlineImage } from './inline-model';
import type { ThemeCatalog } from './theme-model';
import { EMU_PER_PIXEL } from './units';
import { isElement, type XmlElement } from './xml';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function child(parent: XmlElement | undefined, local: string): XmlElement | undefined {
	if (!parent) return undefined;
	for (const node of Array.from(parent.childNodes))
		if (isElement(node) && node.namespaceURI === A_NS && node.localName === local) return node;
	return undefined;
}

/** The border and non-rectangular outline of a picture's `pic:spPr`, when it has either. */
export function readPictureLook(
	spPr: XmlElement | undefined,
): Pick<InlineImage, 'outline' | 'geometry'> {
	const look: Pick<InlineImage, 'outline' | 'geometry'> = {};
	const ln = child(spPr, 'ln');
	const line = ln ? parseDrawingLine(ln) : undefined;
	// A picture has no style line: an `a:ln` without a fill draws nothing.
	if (line?.fill && line.fill.kind !== 'none' && (line.widthEmu ?? 1) > 0) look.outline = line;
	if (child(spPr, 'prstGeom')) {
		const parsed = parseDrawingGeometry(spPr);
		if (parsed.geometry !== 'rect' && !parsed.issue && lookupPresetShape(parsed.geometry))
			look.geometry = {
				preset: parsed.geometry,
				...(parsed.adjustments ? { adjustments: parsed.adjustments } : {}),
			};
	}
	return look;
}

/** Whether a picture draws more than its bitmap: a border, an outline shape or a DrawingML effect. */
export function pictureHasLook(
	image: Pick<InlineImage, 'outline' | 'geometry' | 'effects'>,
): boolean {
	return Boolean(
		image.outline ||
		image.geometry ||
		image.effects?.effects.some((effect) =>
			['glow', 'softEdge', 'reflection', 'innerShadow', 'outerShadow'].includes(effect.kind),
		),
	);
}

/** A picture's border width in CSS pixels (Word's default is 0.75 pt). */
export function pictureOutlineWidthPx(outline: DrawingLine): number {
	return (outline.widthEmu ?? 9525) / 9525;
}

/** A colour resolved through the theme: `#rrggbb` and its opacity. */
export interface PictureLookColor {
	hex: string;
	alpha: number;
}

/**
 * What a picture draws besides its bitmap, resolved through the document theme for Print Layout
 * and PDF export: its border, outline shape, glow, soft edge, reflection and the colour effects
 * that bake into its pixels.
 */
export interface PictureLook {
	outline?: PictureLookColor & {
		widthPx: number;
		join: 'round' | 'bevel' | 'miter';
		/** Dash and gap lengths in pixels, as an SVG dash array. */
		dash?: string;
	};
	geometry?: NonNullable<InlineImage['geometry']>;
	glow?: PictureLookColor & { radiusPx: number };
	softEdgePx?: number;
	reflection?: {
		startAlpha: number;
		endAlpha: number;
		startPosition: number;
		endPosition: number;
		distancePx: number;
		scaleY: number;
		blurPx: number;
	};
	recolor?: BakedEffectSpec;
}

const unit = (value: number | undefined, fallback: number) =>
	Math.min(1, Math.max(0, (value ?? fallback) / 100000));

function lookReflection(effect: DrawingReflection): NonNullable<PictureLook['reflection']> {
	const startPosition = unit(effect.startPosition, 0);
	return {
		startAlpha: unit(effect.startAlpha, 100000),
		endAlpha: unit(effect.endAlpha, 0),
		startPosition,
		endPosition: Math.max(startPosition, unit(effect.endPosition, 100000)),
		distancePx: Math.max(0, (effect.distanceEmu ?? 0) / EMU_PER_PIXEL),
		scaleY: Math.min(2, Math.abs((effect.scaleY ?? -100000) / 100000)),
		blurPx: Math.max(0, (effect.blurRadiusEmu ?? 0) / EMU_PER_PIXEL),
	};
}

/** Resolves a picture's look, or undefined when it draws only its bitmap. */
export function resolvePictureLook(
	image: Pick<InlineImage, 'outline' | 'geometry' | 'effects' | 'pictureFill'>,
	theme?: ThemeCatalog,
): PictureLook | undefined {
	const colors = diagramColorTheme(theme);
	const resolve = (color: DrawingColor | undefined): PictureLookColor | undefined => {
		const resolved = color && resolveDrawingColor(color, colors);
		return resolved ? { hex: resolved.hex, alpha: resolved.alpha } : undefined;
	};
	const look: PictureLook = {};
	const line = image.outline;
	const lineColor = line?.fill?.kind === 'solid' ? resolve(line.fill.color) : undefined;
	if (line && lineColor) {
		const widthPx = pictureOutlineWidthPx(line);
		const units = dashPatternUnits(line.dash);
		const cap = line.cap === 'rnd' ? 'rnd' : undefined;
		look.outline = {
			...lineColor,
			widthPx,
			// Word joins a picture border's corners round unless the line says otherwise.
			join: line.join?.kind ?? 'round',
			...(units ? { dash: capCompensatedDashArray(units, widthPx, cap) } : {}),
		};
	}
	if (image.geometry) look.geometry = image.geometry;
	for (const effect of image.effects?.effects ?? []) {
		if (effect.kind === 'glow') {
			const color = resolve(effect.color);
			const radiusPx = (effect.radiusEmu ?? 0) / EMU_PER_PIXEL;
			if (color && radiusPx > 0) look.glow = { ...color, radiusPx };
		} else if (effect.kind === 'softEdge') {
			const radius = (effect.radiusEmu ?? 0) / EMU_PER_PIXEL;
			if (radius > 0) look.softEdgePx = radius;
		} else if (effect.kind === 'reflection') look.reflection = lookReflection(effect);
	}
	const recolor = pictureEffectBakeSpec(image.pictureFill?.effects, (color) => resolve(color)?.hex);
	if (recolor) look.recolor = recolor;
	return Object.keys(look).length ? look : undefined;
}
