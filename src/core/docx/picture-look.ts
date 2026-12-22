// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture's border and outline shape (`pic:spPr/a:ln` and `a:prstGeom`), read with the shared
// DrawingML readers. Word draws a picture's border outside its edges: the stroke is centred half a
// line width outside the picture (Word 16 PDF of a 3 pt border: the stroke rectangle is 1.5 pt
// outside the image box), and `wp:effectExtent` reserves the whole width.
import { resolveDrawingColor } from '../drawingml/drawing-color';
import { parseDrawingFill, parseDrawingLine } from '../drawingml/drawing-fill';
import { parseDrawingGeometry } from '../drawingml/drawing-geometry';
import type { DrawingColor, DrawingLine } from '../drawingml/types';
import type { DrawingReflection } from '../drawingml/effect-model';
import { pictureEffectBakeSpec, type BakedEffectSpec } from '../drawingml/picture-bake';
import { resolveDrawingOuterShadow } from '../drawingml/drawing-shadow';
import { getCameraHomography, isIdentityHomography } from '../drawingml/camera-homography';
import { capCompensatedDashArray, dashPatternUnits } from '../drawingml/dash-pattern';
import { lookupPresetShape } from '../geometry/preset-shape-evaluator';
import { diagramColorTheme } from './diagram-theme';
import type { InlineImage } from './inline-model';
import type { ThemeCatalog } from './theme-model';
import { EMU_PER_PIXEL } from './units';
import { isElement, type XmlElement } from './xml';
import {
	readScene3DValues,
	readText3DValues,
	type ThreeDReader,
} from '../drawingml/read-3d-values';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function child(parent: XmlElement | undefined, local: string): XmlElement | undefined {
	if (!parent) return undefined;
	for (const node of Array.from(parent.childNodes))
		if (isElement(node) && node.namespaceURI === A_NS && node.localName === local) return node;
	return undefined;
}

const reader3d: ThreeDReader<XmlElement> = {
	attribute: (node, name) => node?.getAttribute(name) ?? undefined,
	child: (node, name) => child(node, name),
};

/** A camera that is not the flat front view: a 3-D rotation Word draws. */
const turned = (scene: NonNullable<InlineImage['picture3d']>['scene']) =>
	Boolean(
		scene &&
		((scene.cameraPreset && scene.cameraPreset !== 'orthographicFront') ||
			scene.cameraRotX ||
			scene.cameraRotY ||
			scene.cameraRotZ),
	);

/** The 3-D of a picture's `pic:spPr` that changes how it looks: a bevel or a turned camera. */
function readPicture3d(spPr: XmlElement | undefined): InlineImage['picture3d'] {
	const sceneElement = child(spPr, 'scene3d');
	const shapeElement = child(spPr, 'sp3d');
	const scene = sceneElement ? readScene3DValues(sceneElement, reader3d) : undefined;
	const shape = shapeElement ? readText3DValues(shapeElement, reader3d) : undefined;
	const bevel = Boolean(shape?.bevelTopType || shape?.bevelBottomType);
	if (!bevel && !turned(scene)) return undefined;
	return { ...(scene ? { scene } : {}), ...(shape ? { shape } : {}) };
}

/** The border, non-rectangular outline and 3-D of a picture's `pic:spPr`, when it has any. */
export function readPictureLook(
	spPr: XmlElement | undefined,
): Pick<InlineImage, 'outline' | 'geometry' | 'picture3d' | 'frameFill'> {
	const look: Pick<InlineImage, 'outline' | 'geometry' | 'picture3d' | 'frameFill'> = {};
	const mat = parseDrawingFill(spPr);
	if (mat) look.frameFill = mat;
	const picture3d = readPicture3d(spPr);
	if (picture3d) look.picture3d = picture3d;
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
	/** The inner shadow: colour, opacity, offset (towards the shadowed edges) and blur, in px. */
	innerShadow?: import('../drawingml/drawing-shadow').DrawingSvgShadow;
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
	/** The top bevel: its gallery type (1 Circle to 12 Art Deco, `drawingml/bevel-shading.ts`) and size. */
	bevel?: { type: number; widthPx: number; heightPx: number };
	/** The camera's measured unit-square homography, when it turns the picture. */
	camera?: import('../drawingml/camera-homography').Homography3;
}

/** DrawingML bevel presets in the bevel gallery's order (`drawingml/bevel-shading.ts` numbers them). */
const BEVEL_TYPES = [
	'circle',
	'relaxedInset',
	'cross',
	'coolSlant',
	'angle',
	'softRound',
	'convex',
	'slope',
	'divot',
	'riblet',
	'hardEdge',
	'artDeco',
];
/** `a:bevelT` without `w`/`h` is 6 pt by 6 pt (ECMA-376 20.1.5.1). */
const DEFAULT_BEVEL_EMU = 76200;

function look3d(picture3d: InlineImage['picture3d']): Pick<PictureLook, 'bevel' | 'camera'> {
	const look: Pick<PictureLook, 'bevel' | 'camera'> = {};
	const shape = picture3d?.shape;
	if (shape && (shape.bevelTopType || shape.bevelTopWidth || shape.bevelTopHeight)) {
		const type = BEVEL_TYPES.indexOf(shape.bevelTopType ?? 'circle') + 1;
		const widthPx = (shape.bevelTopWidth ?? DEFAULT_BEVEL_EMU) / EMU_PER_PIXEL;
		const heightPx = (shape.bevelTopHeight ?? DEFAULT_BEVEL_EMU) / EMU_PER_PIXEL;
		if (type > 0 && widthPx > 0 && heightPx > 0) look.bevel = { type, widthPx, heightPx };
	}
	const camera = getCameraHomography(picture3d?.scene?.cameraPreset);
	if (camera && !isIdentityHomography(camera)) look.camera = camera;
	return look;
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
	image: Pick<InlineImage, 'outline' | 'geometry' | 'effects' | 'pictureFill' | 'picture3d'>,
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
		else if (effect.kind === 'innerShadow') {
			const shadow = resolveDrawingOuterShadow({ ...effect, kind: 'outerShadow' }, colors);
			if (shadow && shadow.opacity > 0) look.innerShadow = shadow;
		}
	}
	const recolor = pictureEffectBakeSpec(image.pictureFill?.effects, (color) => resolve(color)?.hex);
	if (recolor) look.recolor = recolor;
	Object.assign(look, look3d(image.picture3d));
	return Object.keys(look).length ? look : undefined;
}
