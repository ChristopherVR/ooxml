/**
 * smartart-drawing.ts: Drawing-shape view-model helpers for the SmartArt
 * renderer, shared across the React, Vue, and Angular bindings.
 *
 * These back the **pre-computed drawing-shapes** path
 * (`smartArtData.drawingShapes`), which the core engine extracts from
 * `ppt/diagrams/drawing*.xml`. That path is preferred when present and is
 * independent of the SVG-fallback layout engine (`computeSmartArtLayout` in
 * `smartart-layout`), which only runs when no drawing shapes exist.
 *
 * Pure TypeScript (no framework imports). Style helpers (`styleStroke`,
 * `styleShadow`) are reused from `smartart-layout-helpers`.
 */

import { drawingShapeTextFrame } from 'ooxml-core/diagram';
import {
	customGeometryPathsInPixels,
	getShapeType,
	getSubstituteFontFamily,
	isSmartArtConnectorLine,
} from 'ooxml-core/pptx';
import type {
	PptxSmartArtChrome,
	PptxSmartArtData,
	PptxSmartArtDrawingShape,
	SmartArtColorScheme,
	SmartArtStyle,
} from 'ooxml-core/pptx';
import { designTextWidthEm } from 'ooxml-core/text';

import type { CssStyleMap } from './element-style-transform';
import { resolveDrawingShapeGradient } from './smartart-drawing-gradient';
import type { RenderedGradient } from './smartart-drawing-gradient';
import { drawingShapeFillOpacity, drawingShapeLabelColor } from './smartart-drawing-label-color';
import type { DrawingViewBox } from './smartart-drawing-viewbox';
import { styleShadow, styleStroke } from './smartart-layout-helpers';
import { modelPaint } from './svg-paint';
import { getPresetShapeVectorGeometry } from './stroke-outline';
import { svgIdToken } from './svg-id';
import type { SvgTextLine } from './svg-text-lines';
import { centeredSvgTextLines } from './svg-text-lines';
import { smartArtPictureImage, needsSmartArtPictureRefresh } from './smartart-picture-image';
export { refreshSmartArtPictureImage } from './smartart-picture-image';

/** Built-in named colour palettes (mirrors the Vue/React `PALETTES`). */
export const PALETTES: Record<SmartArtColorScheme, string[]> = {
	colorful1: ['#3b82f6', '#22c55e', '#f97316', '#eab308', '#a855f7', '#ec4899'],
	colorful2: ['#6366f1', '#14b8a6', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4'],
	colorful3: ['#0ea5e9', '#84cc16', '#f43e5e', '#a855f7', '#f97316', '#10b981'],
	monochromatic1: ['#3b82f6', '#60a5fa', '#93c5fd', '#bfdbfe', '#2563eb', '#1d4ed8'],
	monochromatic2: ['#6366f1', '#818cf8', '#a5b4fc', '#c7d2fe', '#4f46e5', '#4338ca'],
};

export { drawingShapeFillOpacity, drawingShapeLabelColor };
export { computeDrawingViewBox } from './smartart-drawing-viewbox';
export type { DrawingViewBox } from './smartart-drawing-viewbox';
export type { RenderedGradient, RenderedGradientStop } from './smartart-drawing-gradient';

export const DEFAULT_PALETTE: string[] = PALETTES.colorful1;

/** Pick a colour from `palette`, wrapping `index` around its length. */
export function paletteColour(index: number, palette: string[]): string {
	return palette[index % palette.length];
}

/**
 * Resolve the active colour palette for a SmartArt diagram.
 *
 * Priority: colorTransform fill colours → named scheme → default (colorful1).
 */
export function resolvePalette(data: PptxSmartArtData | undefined): string[] {
	if (!data) {
		return DEFAULT_PALETTE;
	}
	const ctFills = data.colorTransform?.fillColors;
	if (ctFills && ctFills.length > 0) {
		const checked = ctFills.map((color, i) => modelPaint(color, paletteColour(i, DEFAULT_PALETTE)));
		return checked.every((color, i) => color === ctFills[i]) ? ctFills : checked;
	}
	return PALETTES[data.colorScheme ?? 'colorful1'] ?? DEFAULT_PALETTE;
}

/**
 * CSS style map for the chrome wrapper `<div>`. Applies background colour
 * and/or outline border when `chrome` is present.
 */
export function buildChromeStyle(chrome: PptxSmartArtChrome | undefined): CssStyleMap {
	const s: CssStyleMap = {
		width: '100%',
		height: '100%',
		'box-sizing': 'border-box',
		overflow: 'hidden',
	};
	if (!chrome) {
		return s;
	}
	if (chrome.backgroundColor) {
		s['background-color'] = chrome.backgroundColor;
	}
	if (chrome.outlineColor) {
		s['border'] = `${chrome.outlineWidth ?? 1}px solid ${chrome.outlineColor}`;
	}
	return s;
}

/**
 * Which SVG primitive paints a cached shape's body. One discriminant rather than
 * a set of booleans, so a binding's template is a single switch and adding a
 * primitive cannot leave four bindings behind.
 */
export type RenderedShapeKind = 'image' | 'ellipse' | 'path' | 'rect';

/** Projected view-model for a single pre-computed drawing shape. */
export interface RenderedShape {
	key: string;
	/** Which primitive paints the body; see {@link RenderedShapeKind}. */
	kind: RenderedShapeKind;
	/** Preset path and placement transform, set when `kind === 'path'`. */
	pathData?: string;
	pathTransform?: string;
	/** The path is a line between two shapes: it has ends, and nothing inside it to paint. */
	open?: true;
	/**
	 * Gradient to emit in `<defs>` and reference from {@link fill}, when the
	 * cached shape carries `a:gradFill`.
	 */
	gradient?: RenderedGradient;
	x: number;
	y: number;
	width: number;
	height: number;
	rx: number;
	cx: number;
	cy: number;
	/** Paint for the body, or `'none'` when the shape declares `a:noFill`. */
	fill: string;
	/**
	 * Opacity (0..1) to paint a solid {@link fill} at, from the cached colour's
	 * `a:alpha`; absent when opaque. Maps onto SVG `fill-opacity`.
	 */
	fillOpacity?: number;
	stroke: string;
	strokeWidth: number;
	transform: string | undefined;
	/**
	 * Picture fill to draw in place of the body, when the cached shape carries a
	 * resolved `a:blipFill`. SmartArt icon layouts are built from these, and a
	 * renderer that only paints `fill` turns each icon into a coloured box.
	 */
	imageUrl: string | undefined;
	/** Original media needed only while a nonlinear pixel preview is resolving. */
	pictureSource?: PptxSmartArtDrawingShape;
	/**
	 * The shape's authored text, wrapped to its own width and vertically centred
	 * on {@link textY}. Cached SmartArt text is real sentence content, so it is
	 * wrapped rather than cut: dropping the tail of a sentence loses information
	 * the deck was written to carry. Each entry is ready to place as one
	 * `<tspan>` at `textX` / its own `y`.
	 */
	textLines: SvgTextLine[];
	/** SVG transform of the label when it is turned on the canvas (`dsp:txXfrm`). */
	textTransform?: string;
	textX: number;
	textY: number;
	textWidth: number;
	textHeight: number;
	fontColor: string;
	fontSize: number;
	fontFamily?: string;
	fontWeight?: number;
	fontStyle?: 'normal' | 'italic';
}

/**
 * Fraction of a shape's width its label may occupy. DiagramML shapes carry the
 * usual text insets, and wrapping to the full box would let text sit on the
 * outline.
 */
const TEXT_WIDTH_FRACTION = 0.82;
const CJK_SMARTART_TEXT_RE =
	/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
const CJK_SMARTART_LINE_HEIGHT_RATIO = 1.33;
const DEFAULT_SMARTART_LINE_HEIGHT_RATIO = 1.2;

function drawingTextBaseLineHeightRatio(text: string | undefined): number {
	return CJK_SMARTART_TEXT_RE.test(text ?? '')
		? CJK_SMARTART_LINE_HEIGHT_RATIO
		: DEFAULT_SMARTART_LINE_HEIGHT_RATIO;
}

/** The outline of a shape with its own path (`a:custGeom`), in the shape's box. */
function customOutline(shape: PptxSmartArtDrawingShape): { d: string; open: boolean } | undefined {
	const paths = shape.customGeometryPaths;
	if (!paths?.length) return undefined;
	const d = customGeometryPathsInPixels(paths, shape.width, shape.height)
		.map((path) => path.d)
		.join(' ');
	return d ? { d, open: isSmartArtConnectorLine(shape) } : undefined;
}

/** Measures a label in the font it names; `undefined` for a font without known widths. */
function labelWidthEm({ fontFamily, fontWeight, fontStyle }: PptxSmartArtDrawingShape) {
	// The measured advances are those of the upright faces.
	if (!fontFamily || fontStyle === 'italic') return undefined;
	return (line: string) => designTextWidthEm(line, fontFamily, Number(fontWeight ?? 400) >= 600);
}

/** Which primitive paints this shape's body, from its preset type. */
function resolveShapeKind(shape: PptxSmartArtDrawingShape, hasImage: boolean): RenderedShapeKind {
	if (hasImage) {
		return 'image';
	}
	const normalized = (shape.shapeType ?? '').trim().toLowerCase();
	if (normalized === 'ellipse' || normalized === 'oval') {
		return 'ellipse';
	}
	const identityPresets = new Set(['rect', 'flowchartprocess', 'roundrect']);
	return identityPresets.has(normalized) || normalized.length === 0 ? 'rect' : 'path';
}

function drawingShapeTransform(
	shape: PptxSmartArtDrawingShape,
	cx: number,
	cy: number,
): string | undefined {
	const transforms: string[] = [];
	if (shape.rotation) {
		transforms.push(`rotate(${shape.rotation} ${cx} ${cy})`);
	}
	if (shape.flipHorizontal || shape.flipVertical) {
		transforms.push(
			`translate(${cx} ${cy}) scale(${shape.flipHorizontal ? -1 : 1} ${shape.flipVertical ? -1 : 1}) translate(${-cx} ${-cy})`,
		);
	}
	return transforms.length > 0 ? transforms.join(' ') : undefined;
}

/**
 * Project raw `PptxSmartArtDrawingShape`s into `RenderedShape` view-models,
 * rebasing positions relative to the viewBox origin.
 */
export function projectDrawingShapes(
	elementId: string,
	shapes: PptxSmartArtDrawingShape[],
	viewBox: DrawingViewBox,
	palette: string[],
	style: SmartArtStyle,
): RenderedShape[] {
	const { minX, minY } = viewBox;
	const sw = styleStroke(style);

	return shapes.map((shape, i): RenderedShape => {
		const gradient = shape.fillNone
			? undefined
			: resolveDrawingShapeGradient(shape, svgIdToken(`${elementId}-dspgrad-${shape.id}-${i}`));
		// Precedence: authored transparency, then gradient, then a pattern's
		// foreground (the closest flat stand-in for one), then solid, then palette.
		const fill = shape.fillNone
			? 'none'
			: gradient
				? `url(#${gradient.id})`
				: modelPaint(
						shape.fillPatternForegroundColor ?? shape.fillColor,
						paletteColour(i, palette),
					);
		const fillOpacity = gradient ? undefined : drawingShapeFillOpacity(shape);
		const relX = shape.x - minX;
		const relY = shape.y - minY;
		const kind = resolveShapeKind(shape, Boolean(shape.fillImageUrl));
		const rx =
			getShapeType(shape.shapeType) === 'roundRect' ? Math.min(shape.width, shape.height) * 0.1 : 0;
		const cx = relX + shape.width / 2;
		const cy = relY + shape.height / 2;
		const stroke = modelPaint(shape.strokeColor, sw > 0 ? 'rgba(255,255,255,0.3)' : 'none');
		const transform = drawingShapeTransform(shape, cx, cy);
		const custom = kind === 'path' ? customOutline(shape) : undefined;
		const presetGeometry =
			kind === 'path' && !custom
				? getPresetShapeVectorGeometry(
						shape.shapeType,
						shape.width,
						shape.height,
						shape.shapeAdjustments,
					)
				: undefined;
		const fontSize = shape.fontSize ?? Math.max(8, Math.min(14, shape.height * 0.2));
		const frame = drawingShapeTextFrame(shape);
		const textCenterX = frame.x - minX + frame.width / 2;
		const textCenterY = frame.y - minY + frame.height / 2;
		const textWrapWidth = frame.authored ? frame.width : shape.width * TEXT_WIDTH_FRACTION;
		const authoredLineHeightRatio = shape.lineHeightRatio ?? 1;
		const lineHeightRatio =
			drawingTextBaseLineHeightRatio(shape.text) * authoredLineHeightRatio +
			(shape.lineSpacingAfterRatio ?? 0);
		const lineHeight =
			shape.lineHeight !== undefined || shape.lineSpacingAfter !== undefined
				? (shape.lineHeight ??
						fontSize * drawingTextBaseLineHeightRatio(shape.text) * authoredLineHeightRatio) +
					(shape.lineSpacingAfter ?? 0)
				: undefined;

		return {
			key: `${elementId}-dsp-${shape.id}-${i}`,
			kind,
			...(custom?.open ? { open: true as const } : {}),
			...((custom ?? presetGeometry)
				? {
						pathData: (custom ?? presetGeometry)!.d,
						pathTransform: [transform, `translate(${relX} ${relY})`].filter(Boolean).join(' '),
					}
				: {}),
			...(gradient ? { gradient } : {}),
			...(fillOpacity !== undefined ? { fillOpacity } : {}),
			x: relX,
			y: relY,
			width: shape.width,
			height: shape.height,
			rx,
			cx,
			cy,
			fill,
			...(fillOpacity !== undefined ? { fillOpacity } : {}),
			stroke,
			strokeWidth: shape.strokeWidth ?? sw,
			transform,
			imageUrl: smartArtPictureImage(shape),
			...(needsSmartArtPictureRefresh(shape) ? { pictureSource: shape } : {}),
			textLines: shape.text
				? centeredSvgTextLines(shape.text, fontSize, {
						maxWidth: textWrapWidth,
						centerY: textCenterY,
						lineHeight,
						lineHeightRatio,
						widthEm: frame.authored ? labelWidthEm(shape) : undefined,
					})
				: [],
			...(frame.authored && shape.textFrameRotation
				? { textTransform: `rotate(${shape.textFrameRotation} ${textCenterX} ${textCenterY})` }
				: {}),
			textX: textCenterX,
			textY: textCenterY,
			textWidth: frame.width,
			textHeight: frame.height,
			fontColor: modelPaint(shape.fontColor, drawingShapeLabelColor(shape, shapes, i, fill)),
			fontSize,
			fontFamily: shape.fontFamily ? getSubstituteFontFamily(shape.fontFamily) : undefined,
			fontWeight: shape.fontWeight,
			fontStyle: shape.fontStyle,
		};
	});
}

/** Drop-shadow filter string for the given style intensity. */
export function styleShadowFilter(style: SmartArtStyle): string | undefined {
	return styleShadow(style);
}
