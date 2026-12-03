// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Draws a shape as SVG from its preset geometry (the shared DrawingML geometry tables), fill and
// outline, with its text centred inside. The editor, Print Layout and tests all use this one drawing.
import {
	resolveThemeEffectStyle,
	resolveThemeFillStyle,
	resolveThemeLineStyle,
} from '../drawingml/format-scheme';
import {
	drawingColorCss,
	resolveDrawingColor,
	resolveDrawingOuterShadow,
	parseCustomGeometry,
	drawingPathData,
} from '../drawingml/index';
import type { DrawingColor, DrawingFill, DrawingLine, DrawingSvgShadow } from '../drawingml/index';
import { evaluatePresetShape, lookupPresetShape } from '../geometry/preset-shape-evaluator';
import { imageRectFromCrop } from '../geometry/picture-crop';
import { normalizeHexColor } from '../color/color-primitives';
import { automaticTextColor } from '../color/contrast';
import { diagramColorTheme } from './diagram-theme';
import {
	DEFAULT_SHAPE_FILL,
	DEFAULT_SHAPE_LINE,
	DEFAULT_SHAPE_LINE_EMU,
	isLinePreset,
	type ShapeSpec,
} from './shape-model';
import type { ThemeCatalog } from './theme-model';
import type { InlineImage } from './inline-model';
import { capCompensatedDashArray, dashPatternUnits } from '../drawingml/dash-pattern';
import { appendSvg, createSvg, setSvgAttributes } from '../drawingml/svg-elements';
import { appendShapeEffectFilter } from '../drawingml/shape-effect-filter';
import { appendShapeReflection } from '../drawingml/shape-reflection';
import { buildXml, parseXml, type XmlElement } from '../xml/index';
import { EMU_PER_PIXEL } from './units';

const round = (value: number) => Math.round(value * 100) / 100;

/** A colour as CSS, resolved through the document theme. */
export function shapeColorCss(color: DrawingColor, theme?: ThemeCatalog): string | undefined {
	return drawingColorCss(resolveDrawingColor(color, diagramColorTheme(theme)));
}

/** The paint of an outline: its solid colour, none, or the default style's darker accent. */
function linePaint(fill: DrawingFill | undefined, theme?: ThemeCatalog): string {
	if (fill?.kind === 'none') return 'none';
	if (fill?.kind === 'solid') return shapeColorCss(fill.color, theme) ?? DEFAULT_SHAPE_LINE;
	return DEFAULT_SHAPE_LINE;
}

/** The paint of a fill: a CSS colour, or `none`. A gradient takes its first stop. */
function fillPaint(fill: DrawingFill | undefined, theme?: ThemeCatalog): string {
	if (!fill) return DEFAULT_SHAPE_FILL;
	if (fill.kind === 'none') return 'none';
	if (fill.kind === 'solid') return shapeColorCss(fill.color, theme) ?? DEFAULT_SHAPE_FILL;
	if (fill.kind === 'gradient' && fill.stops[0])
		return shapeColorCss(fill.stops[0].color, theme) ?? DEFAULT_SHAPE_FILL;
	return DEFAULT_SHAPE_FILL;
}

export interface ShapeAppearance {
	fill: string;
	stroke: string;
	strokeWidthPx: number;
	dash?: string;
	lineJoin?: NonNullable<DrawingLine['join']>['kind'];
	lineCap?: 'round' | 'square';
}

/** Resolves `spPr` fill, falling back to `wps:style/a:fillRef` through the theme format scheme (#585). */
function resolvedShapeFill(spec: ShapeSpec, theme?: ThemeCatalog): DrawingFill | undefined {
	if (spec.fill) return spec.fill;
	if (!spec.fillRef) return undefined;
	if (theme?.formatScheme) {
		const themed = resolveThemeFillStyle(
			theme.formatScheme,
			spec.fillRef.index,
			spec.fillRef.color,
		);
		if (themed) return themed;
	}
	return spec.fillRef.color ? { kind: 'solid', color: spec.fillRef.color } : undefined;
}

/** The outline properties before paint decides whether the line is visible. */
export function resolveShapeLine(spec: ShapeSpec, theme?: ThemeCatalog): DrawingLine | undefined {
	const ref = spec.lineRef;
	if (!ref) return spec.line;
	const scheme = theme?.formatScheme;
	const themed = scheme && resolveThemeLineStyle(scheme, ref.index, ref.color);
	// Word's built-in theme supplies 1, 1.5 and 2 pt widths when the package omits the scheme.
	const widthEmu = scheme ? undefined : [12700, 19050, 25400][ref.index - 1];
	const fallback: DrawingLine = {
		...(widthEmu !== undefined ? { widthEmu } : {}),
		...(ref.color ? { fill: { kind: 'solid', color: ref.color } } : {}),
	};
	return { ...(themed ?? fallback), ...spec.line };
}

/** The paint a shape ends up with, with Word's default style behind whatever the shape sets. */
export function shapeAppearance(spec: ShapeSpec, theme?: ThemeCatalog): ShapeAppearance {
	const line = resolveShapeLine(spec, theme);
	const strokeWidthPx = (line?.widthEmu ?? DEFAULT_SHAPE_LINE_EMU) / EMU_PER_PIXEL;
	const dashUnits = dashPatternUnits(line?.dash);
	const lineCap = line?.cap === 'rnd' ? 'round' : line?.cap === 'sq' ? 'square' : undefined;
	return {
		fill: isLinePreset(spec.preset) ? 'none' : fillPaint(resolvedShapeFill(spec, theme), theme),
		stroke: linePaint(line?.fill, theme),
		strokeWidthPx,
		...(line?.join ? { lineJoin: line.join.kind } : {}),
		...(lineCap ? { lineCap } : {}),
		...(dashUnits
			? {
					dash: capCompensatedDashArray(
						dashUnits,
						strokeWidthPx,
						lineCap === 'round' ? 'rnd' : undefined,
					),
				}
			: {}),
	};
}

/** Word's automatic text colour on a shape's fill. */
export const shapeTextColor = (fill: string): string =>
	(automaticTextColor(fill) ?? '#000000').toUpperCase();

/**
 * The colour of a shape's text where its runs set none: the `wps:style` font reference colour as
 * Word draws it, or the automatic text colour where the style has no font reference.
 */
export function shapeDefaultTextColor(spec: ShapeSpec, theme?: ThemeCatalog): string {
	const font = spec.fontColor && shapeColorCss(spec.fontColor, theme);
	return font && /^#[0-9a-f]{6}$/i.test(font)
		? font
		: shapeTextColor(fillPaint(resolvedShapeFill(spec, theme), theme));
}

const FONT_PX = 14.67;

/** Breaks `lines` to fit `widthPx` with an average-width estimate (no measuring in the core). */
export function wrapShapeText(
	lines: readonly string[],
	widthPx: number,
	fontPx = FONT_PX,
): string[] {
	const perLine = Math.max(1, Math.floor(widthPx / (fontPx * 0.52)));
	return lines.flatMap((line) => {
		if (line.length <= perLine) return [line];
		const out: string[] = [];
		let current = '';
		for (const word of line.split(/\s+/)) {
			if (current && current.length + 1 + word.length > perLine) {
				out.push(current);
				current = word;
			} else current = current ? `${current} ${word}` : word;
		}
		return [...out, current];
	});
}

/** Resolves a picture shadow for Print Layout and PDF export. */
export function drawingPictureShadow(
	image: InlineImage,
	theme?: ThemeCatalog,
): DrawingSvgShadow | undefined {
	const effect = image.effects?.effects.find((effect) => effect.kind === 'outerShadow');
	if (!effect) return undefined;
	// Skewed shadows and the placement of scaled shadows on rotated or flipped pictures are separate effects.
	const { transform } = image;
	const rectangle =
		image.partName && !transform?.rotation && !transform?.flipH && !transform?.flipV
			? image
			: undefined;
	return resolveDrawingOuterShadow(effect, diagramColorTheme(theme), rectangle);
}

/** Room around a zero-extent shape for its blurred shadow or glow, in pixels. */
const EFFECT_PAD = 200;

/** The preset's geometry at its true size, or at a pixel minimum when a zero extent breaks it. */
function presetGeometry(spec: ShapeSpec, w: number, h: number) {
	const exact = evaluatePresetShape(spec.preset, w, h, spec.adjustments);
	if (!exact || (w >= 1 && h >= 1)) return exact;
	const sound = exact.paths.every((path) => !/NaN|Infinity/.test(path.d));
	return sound
		? exact
		: evaluatePresetShape(spec.preset, Math.max(1, w), Math.max(1, h), spec.adjustments);
}

function appendShapeContent(
	parent: ReturnType<typeof createSvg>,
	spec: ShapeSpec,
	w: number,
	h: number,
	theme: ThemeCatalog | undefined,
	defs: ReturnType<typeof createSvg>,
	idPrefix: string,
): boolean {
	if (spec.groupChildren?.length) {
		const extent = spec.groupExtent ?? { xPx: 0, yPx: 0, widthPx: w, heightPx: h };
		// Map coordinates into the output space before painting physical strokes and text.
		const sx = extent.widthPx > 0 ? w / extent.widthPx : 1;
		const sy = extent.heightPx > 0 ? h / extent.heightPx : 1;
		const transform = [
			spec.rotation ? `rotate(${Number(spec.rotation)} ${round(w / 2)} ${round(h / 2)})` : '',
			spec.flipH || spec.flipV
				? `translate(${spec.flipH ? w : 0} ${spec.flipV ? h : 0}) scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1})`
				: '',
		]
			.filter(Boolean)
			.join(' ');
		const group = appendSvg(parent, 'g', transform ? { transform } : {});
		spec.groupChildren.forEach((child, index) => {
			const turnedPicture =
				child.shape.picturePart && Math.abs(child.shape.rotation ?? 0) % 180 === 90;
			// At a quarter turn Word scales the picture along the group's page axes.
			const width = Math.max(0.01, child.widthPx * (turnedPicture ? sy : sx));
			const height = Math.max(0.01, child.heightPx * (turnedPicture ? sx : sy));
			const x =
				(child.xPx - extent.xPx) * sx + (turnedPicture ? (child.widthPx * sx - width) / 2 : 0);
			const y =
				(child.yPx - extent.yPx) * sy + (turnedPicture ? (child.heightPx * sy - height) / 2 : 0);
			const childGroup = appendSvg(group, 'g', {
				transform: `translate(${round(x)} ${round(y)})`,
			});
			appendShapeContent(
				childGroup,
				child.shape,
				width,
				height,
				theme,
				defs,
				`${idPrefix}-${index}`,
			);
		});
		return true;
	}
	const customPaths = spec.customGeometryXml
		? parseCustomGeometry(
				parseXml(spec.customGeometryXml).documentElement,
				w * EMU_PER_PIXEL,
				h * EMU_PER_PIXEL,
			)
		: undefined;
	const geometry = customPaths
		? {
				paths: customPaths.map((path) => ({
					d: drawingPathData(path, w, h),
					fill: path.fill,
					stroke: path.stroke,
				})),
				fillNone: false,
				textRect: undefined,
			}
		: lookupPresetShape(spec.preset)
			? presetGeometry(spec, w, h)
			: undefined;
	if (!geometry) return false;
	const transform = [
		spec.rotation ? `rotate(${Number(spec.rotation)} ${round(w / 2)} ${round(h / 2)})` : '',
		spec.flipH || spec.flipV
			? `translate(${spec.flipH ? w : 0} ${spec.flipV ? h : 0}) scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1})`
			: '',
	]
		.filter(Boolean)
		.join(' ');
	const effects =
		spec.effects ??
		(spec.effectRef &&
			theme?.formatScheme &&
			resolveThemeEffectStyle(theme.formatScheme, spec.effectRef.index, spec.effectRef.color));
	const filterId = `${idPrefix}-shadow`;
	const hasEffects =
		effects && appendShapeEffectFilter(defs, filterId, effects, diagramColorTheme(theme));
	if (hasEffects && (w < 1 || h < 1)) {
		// A level line has an empty bounding box, so its filter region is set in user space.
		const filter = [...defs.childNodes].find(
			(node) => (node as XmlElement).getAttribute?.('id') === filterId,
		) as XmlElement | undefined;
		if (filter)
			setSvgAttributes(filter, {
				filterUnits: 'userSpaceOnUse',
				x: -EFFECT_PAD,
				y: -EFFECT_PAD,
				width: round(w + 2 * EFFECT_PAD),
				height: round(h + 2 * EFFECT_PAD),
			});
	}
	const placement = transform ? appendSvg(parent, 'g', { transform }) : parent;
	const group = appendSvg(placement, 'g', hasEffects ? { filter: `url(#${filterId})` } : {});
	const picture = spec.picturePart;
	if (picture && spec.fill?.kind === 'picture' && w > 0 && h > 0) {
		const { crop, effects } = spec.fill;
		const rect = imageRectFromCrop(
			{ x: 0, y: 0, width: w, height: h },
			{
				cropLeft: 0,
				cropTop: 0,
				cropRight: 0,
				cropBottom: 0,
				...crop,
			},
		);
		const opacity =
			effects?.reduce(
				(alpha, effect) => (effect.kind === 'alphaModFix' ? alpha * effect.amount : alpha),
				1,
			) ?? 1;
		const clipId = `${idPrefix}-picture`;
		const needsClip =
			spec.preset !== 'rect' ||
			spec.customGeometryXml ||
			rect.x !== 0 ||
			rect.y !== 0 ||
			rect.width !== w ||
			rect.height !== h;
		if (needsClip) {
			const clip = appendSvg(defs, 'clipPath', { id: clipId });
			for (const path of geometry.paths)
				if (path.fill !== 'none') appendSvg(clip, 'path', { d: path.d });
		}
		appendSvg(group, 'image', {
			...rect,
			preserveAspectRatio: 'none',
			'data-docx-picture-part': picture.partName,
			'data-docx-picture-type': picture.contentType,
			...(needsClip ? { 'clip-path': `url(#${clipId})` } : {}),
			...(opacity < 1 ? { opacity: Math.max(0, opacity) } : {}),
		});
	}
	const look = shapeAppearance(spec, theme);
	for (const path of geometry.paths) {
		appendSvg(group, 'path', {
			d: path.d,
			fill: picture || geometry.fillNone || path.fill === 'none' ? 'none' : look.fill,
			stroke: path.stroke === false ? 'none' : look.stroke,
			'stroke-width': look.strokeWidthPx,
			...(look.lineJoin ? { 'stroke-linejoin': look.lineJoin } : {}),
			...(look.lineCap ? { 'stroke-linecap': look.lineCap } : {}),
			...(look.dash ? { 'stroke-dasharray': look.dash } : {}),
		});
	}
	const textRect = geometry.textRect ?? { l: 0, t: 0, r: w, b: h };
	const fontPx = spec.groupTextSizePt ? (spec.groupTextSizePt * 4) / 3 : FONT_PX;
	const lines = spec.text?.some(Boolean)
		? wrapShapeText(spec.text, textRect.r - textRect.l - 14, fontPx)
		: [];
	if (lines.length) {
		const text = appendSvg(group, 'text', {
			'font-family': 'Calibri,Arial,sans-serif',
			'font-size': fontPx,
			fill: normalizeHexColor(spec.textColor, shapeDefaultTextColor(spec, theme)),
			'text-anchor': 'middle',
			'dominant-baseline': 'central',
		});
		const lineHeight = fontPx * 1.2;
		const first = (textRect.t + textRect.b) / 2 - ((lines.length - 1) * lineHeight) / 2;
		lines.forEach((line, index) => {
			appendSvg(text, 'tspan', {
				x: round((textRect.l + textRect.r) / 2),
				y: round(first + index * lineHeight),
			}).textContent = line;
		});
	}
	const reflection = effects?.effects.find((effect) => effect.kind === 'reflection');
	if (reflection) appendShapeReflection(defs, group, `${idPrefix}-reflection`, w, h, reflection);
	return true;
}

/** Standalone `<svg>` for the shape at the given size, or undefined for an unknown preset. */
export function shapeSvg(
	spec: ShapeSpec,
	widthPx: number,
	heightPx: number,
	theme?: ThemeCatalog,
	idPrefix = 'shape',
): string | undefined {
	// The drawing keeps its true extent (a line or connector may have none across it, and stays
	// level); only the svg box is at least a pixel.
	const w = Math.max(0, widthPx);
	const h = Math.max(0, heightPx);
	const svg = createSvg();
	setSvgAttributes(svg, {
		width: round(Math.max(1, w)),
		height: round(Math.max(1, h)),
		viewBox: `0 0 ${round(Math.max(1, w))} ${round(Math.max(1, h))}`,
		style: 'overflow:visible',
		role: 'img',
		'aria-label': spec.groupChildren?.length
			? 'Group'
			: lookupPresetShape(spec.preset)
				? spec.preset
				: 'Shape',
	});
	const defs = appendSvg(svg, 'defs');
	if (!appendShapeContent(svg, spec, w, h, theme, defs, idPrefix)) return undefined;
	if (!defs.childNodes.length) svg.removeChild(defs);
	return buildXml(svg);
}

/**
 * A drawing's shape as SVG at the drawing's size. When the drawing carries its text box content as
 * paragraphs, the shape is drawn without its own centred text: the paragraphs are laid over it.
 */
export function drawingShapeSvg(
	image: Pick<InlineImage, 'shape' | 'textBoxContent' | 'widthPx' | 'heightPx'>,
	theme?: ThemeCatalog,
	idPrefix?: string,
): string | undefined {
	if (!image.shape) return undefined;
	const { text: _text, ...geometry } = image.shape;
	return shapeSvg(
		image.textBoxContent ? geometry : image.shape,
		image.widthPx,
		image.heightPx,
		theme,
		idPrefix,
	);
}
