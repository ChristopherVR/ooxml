/**
 * Headless SVG exporter: converts parsed {@link PptxSlide} data to
 * SVG XML strings without requiring a browser DOM.
 *
 * All output is generated via string concatenation so the exporter
 * works in any JavaScript runtime (Node, Bun, Deno, Workers, etc.).
 *
 * @module converter/SvgExporter
 */

import type { ChartPptxElement, PptxElement } from '../core/types/elements';
import { assertWholePresentation } from '../core/core/runtime/slide-selection';
import { customGeometryPathsInPixels } from '../core/geometry/custom-geometry';
import type { PptxSlide, PptxData } from '../core/types/presentation';
import type { TextSegment, TextStyle } from '../core/types/text';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import { wrapSvgImageCrop } from './svg-image-crop';
import { buildImageEffectsFilter, splitImageEffectsOpacity } from './svg-image-effects';
import { svgBulletSegments } from './svg-bullet-markers';
import { svgScriptSegments } from './svg-script-fonts';
import { svgCapsSegments } from './svg-caps-text';
import { svgSymbolSegments } from './svg-symbol-text';
import {
	fitSvgText,
	svgTextBaselines,
	svgTextLines,
	type SvgTextMeasurer,
	type SvgTextWidthOverride,
} from './svg-text-lines';
import {
	renderChartSvg,
	renderContentPartSvg,
	renderMediaPreviewSvg,
	renderModel3DPreviewSvg,
	renderOlePreviewSvg,
	renderSmartArtSvg,
	renderZoomPreviewSvg,
} from './svg-rich-elements';
import { buildChartGradientDef, chartGradientMarkup } from '../../drawingml';
import { dashPatternUnits } from '../../drawingml/dash-pattern';
import { at } from '../../geometry/indexed';
import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import { EMU_PER_PIXEL } from '../../units/constants';
import { isEastAsianChar } from '../../text/east-asian';
import { isXfrmEmuUnchanged } from '../core/utils/xfrm-emu-resolution';
import { presetGeometryForCropShape } from '../core/utils/crop-shape-geometry';
import { xmlHasChild, xmlPath } from '../core/utils/xml-access';

// ────────────────────────────────────────────────────────────────────
// Public options
// ────────────────────────────────────────────────────────────────────

/**
 * Options controlling SVG export behaviour.
 */
export interface SvgExportOptions {
	/** Include hidden slides when exporting all. Default `false`. */
	includeHidden?: boolean | undefined;
	/** Slide indices to export (0-based). If omitted, all slides are exported. */
	slideIndices?: number[] | undefined;
	/** Default font family when the element does not specify one. */
	defaultFontFamily?: string;
	/** Omit the slide background for a transparent Zoom preview. */
	transparentBackground?: boolean;
	/** Default font size in CSS pixels when the element does not specify one. */
	defaultFontSize?: number;
	/** Optional host font metrics. Headless exports fall back to measured font tables. */
	measureText?: SvgTextMeasurer;
	/** The authored advance to preserve when drawing a run with a substitute font. */
	substituteTextWidth?: SvgTextWidthOverride;
	/** Reflow SmartArt text in its authored frame when the host supplies the presentation fonts. */
	wrapSmartArtLabels?: boolean;
	/** Apply text box insets and shrink-to-fit for a physical-size export. */
	physicalTextSize?: boolean;
	/** Theme colour for linked runs without an authored colour override. */
	hyperlinkColor?: string | undefined;
	/** Resolve an authored text field using the context of this slide. */
	fieldText?: (segment: TextSegment) => string;
	/** Supplies the chart's local SVG markup. An omitted result uses the default drawing. */
	chartSvg?: (element: ChartPptxElement) => string | undefined;
	/** Reports any element whose drawing falls back to a placeholder. */
	onPlaceholder?: (kind: PptxElement['type']) => void;
}

// ────────────────────────────────────────────────────────────────────
// XML helpers
// ────────────────────────────────────────────────────────────────────

const SVG_NS = 'http://www.w3.org/2000/svg';
const XLINK_NS = 'http://www.w3.org/1999/xlink';

/** Escape the five XML-reserved characters. */
function escXml(s: string): string {
	return s
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&apos;');
}

/** Build an XML attribute string from a record. Values are escaped. */
function attrs(map: Record<string, string | number | undefined>): string {
	let out = '';
	for (const [k, v] of Object.entries(map)) {
		if (v !== undefined && v !== '') {
			out += ` ${k}="${escXml(String(v))}"`;
		}
	}
	return out;
}

// ────────────────────────────────────────────────────────────────────
// Resolved defaults
// ────────────────────────────────────────────────────────────────────

function resolveDefaults(opts?: SvgExportOptions) {
	return {
		defaultFontFamily: opts?.defaultFontFamily ?? 'Arial',
		defaultFontSize: opts?.defaultFontSize ?? 18,
		measureText: opts?.measureText,
		substituteTextWidth: opts?.substituteTextWidth,
		wrapSmartArtLabels: opts?.wrapSmartArtLabels === true,
		physicalTextSize: opts?.physicalTextSize === true,
		hyperlinkColor: opts?.hyperlinkColor,
		fieldText: opts?.fieldText,
		chartSvg: opts?.chartSvg,
		onPlaceholder: opts?.onPlaceholder,
	};
}

// ────────────────────────────────────────────────────────────────────
// Per-export render context (markers, defs, counters)
// ────────────────────────────────────────────────────────────────────

interface RenderContext {
	defs: string[];
	/** color → markerId, so duplicate-colored arrows reuse one <marker> def. */
	markerCache: Map<string, string>;
	markerIdCounter: number;
	/** Slide index used to namespace generated filter ids across slides. */
	slideIndex: number;
	/** Counter for image-effects filter ids within a slide. */
	filterCounter: number;
	/** Counter for gradient def ids within a slide. */
	gradientCounter: number;
	pictureClipCounter: number;
}

function createRenderContext(slideIndex = 0): RenderContext {
	return {
		defs: [],
		markerCache: new Map(),
		markerIdCounter: 0,
		slideIndex,
		filterCounter: 0,
		gradientCounter: 0,
		pictureClipCounter: 0,
	};
}

function registerGradient(
	ctx: RenderContext,
	spec: {
		type?: 'linear' | 'radial' | undefined;
		angle?: number | undefined;
		stops: ReadonlyArray<{ color: string; position: number; opacity?: number | undefined }>;
	},
): string | undefined {
	if (!spec.stops.length) return undefined;
	const id = `grad_${ctx.slideIndex}_${++ctx.gradientCounter}`;
	const def = buildChartGradientDef(id, {
		type: spec.type ?? 'linear',
		stops: spec.stops.map((s) => ({
			color: s.color,
			position: s.position <= 1 ? s.position * 100 : s.position,
			...(s.opacity !== undefined && { opacity: s.opacity }),
		})),
		...(spec.angle !== undefined && { angle: spec.angle }),
	});
	const markup = chartGradientMarkup(def);
	if (!markup) return undefined;
	ctx.defs.push(markup);
	return `url(#${id})`;
}

function splitTopLevelCommas(input: string): string[] {
	const parts: string[] = [];
	let depth = 0;
	let start = 0;
	for (let i = 0; i < input.length; i++) {
		const ch = input.charCodeAt(i);
		if (ch === 40 /* ( */) {
			depth += 1;
		} else if (ch === 41 /* ) */ && depth > 0) {
			depth -= 1;
		} else if (ch === 44 /* , */ && depth === 0) {
			parts.push(input.slice(start, i).trim());
			start = i + 1;
		}
	}
	parts.push(input.slice(start).trim());
	return parts;
}

function parseGradientStop(
	part: string,
	index: number,
	total: number,
): { color: string; position: number } | undefined {
	let color = part;
	let position = (index / Math.max(1, total - 1)) * 100;
	if (part.endsWith('%')) {
		let wsEnd = part.length - 1;
		while (wsEnd > 0 && !/\s/.test(part[wsEnd - 1]!)) {
			wsEnd -= 1;
		}
		if (wsEnd > 0) {
			const token = part.slice(wsEnd, -1);
			if (/^-?\d+(?:\.\d+)?$/.test(token)) {
				const leading = part.slice(0, wsEnd).trim();
				if (leading) {
					color = leading;
					position = Number(token);
				}
			}
		}
	}
	return color && Number.isFinite(position) ? { color, position } : undefined;
}

function parseCssGradientSpec(css: string):
	| {
			type: 'linear' | 'radial';
			angle?: number;
			stops: Array<{ color: string; position: number }>;
	  }
	| undefined {
	const trimmed = css.trim();
	if (!trimmed.endsWith(')')) return undefined;
	const lower = trimmed.toLowerCase();
	let type: 'linear' | 'radial';
	let inner: string;
	if (lower.startsWith('linear-gradient(')) {
		type = 'linear';
		inner = trimmed.slice('linear-gradient('.length, -1).trim();
	} else if (lower.startsWith('radial-gradient(')) {
		type = 'radial';
		inner = trimmed.slice('radial-gradient('.length, -1).trim();
	} else {
		return undefined;
	}
	if (!inner) return undefined;

	const rawParts = splitTopLevelCommas(inner);
	let cssDeg = 180;
	let stopParts = rawParts;
	if (type === 'linear' && rawParts.length > 0 && /^-?\d+(?:\.\d+)?deg$/i.test(rawParts[0]!)) {
		cssDeg = Number(rawParts[0]!.slice(0, -3));
		stopParts = rawParts.slice(1);
	} else if (
		type === 'radial' &&
		rawParts.length >= 3 &&
		/^(?:circle|ellipse|closest-|farthest-|at\b)/i.test(rawParts[0]!)
	) {
		stopParts = rawParts.slice(1);
	}

	const stops: Array<{ color: string; position: number }> = [];
	for (let i = 0; i < stopParts.length; i++) {
		const stop = parseGradientStop(stopParts[i]!, i, stopParts.length);
		if (stop) stops.push(stop);
	}
	if (stops.length < 2) return undefined;
	if (type === 'linear') {
		// CSS linear-gradient angle: 0deg = bottom-to-top, 90deg = left-to-right;
		// OOXML linear gradient angle: 0deg = left-to-right, 90deg = top-to-bottom.
		const ooxmlAngle = (((cssDeg - 90) % 360) + 360) % 360;
		return { type: 'linear', angle: ooxmlAngle, stops };
	}
	return { type: 'radial', stops };
}

function strokeDashArray(dash: string | undefined, strokeWidth: number): string | undefined {
	if (!dash || dash === 'solid') return undefined;
	const units = dashPatternUnits(dash);
	if (!units?.length) return undefined;
	const scale = Math.max(1, strokeWidth);
	return units.map((u) => +(u * scale).toFixed(2)).join(' ');
}

/**
 * Get or create an arrow marker for `color`. Markers are memoized in the
 * render context so that decks with hundreds of identically-colored
 * connectors only emit one `<marker>` def per color.
 */
function getOrCreateArrowMarker(ctx: RenderContext, color: string): string {
	const key = color;
	const cached = ctx.markerCache.get(key);
	if (cached) {
		return cached;
	}
	const id = `arrow_${++ctx.markerIdCounter}`;
	const svg =
		`<marker id="${id}" markerWidth="10" markerHeight="7" refX="10" refY="3.5" orient="auto" markerUnits="strokeWidth">` +
		`<polygon points="0 0, 10 3.5, 0 7" fill="${escXml(color)}" />` +
		`</marker>`;
	ctx.defs.push(svg);
	ctx.markerCache.set(key, id);
	return id;
}

// ────────────────────────────────────────────────────────────────────
// Element renderers
// ────────────────────────────────────────────────────────────────────

function renderTransform(el: PptxElement): string {
	const parts: string[] = [];
	parts.push(`translate(${el.x},${el.y})`);
	if (el.rotation) {
		parts.push(`rotate(${el.rotation},${el.width / 2},${el.height / 2})`);
	}
	const flipX = 'flipHorizontal' in el && el.flipHorizontal;
	const flipY = 'flipVertical' in el && el.flipVertical;
	if (flipX || flipY) {
		parts.push(`translate(${flipX ? el.width : 0},${flipY ? el.height : 0})`);
		parts.push(`scale(${flipX ? -1 : 1},${flipY ? -1 : 1})`);
	}
	return parts.join(' ');
}

function renderText(el: PptxElement, defaults: ReturnType<typeof resolveDefaults>): string {
	if (el.type !== 'text' && el.type !== 'shape' && el.type !== 'connector') {
		return '';
	}
	const text = el.text ?? '';
	const fieldText = defaults.fieldText;
	if (!text && (!fieldText || !el.textSegments?.length)) {
		return '';
	}

	let style =
		defaults.physicalTextSize && el.rawXml?.['p:txBody']
			? {
					...el.textStyle,
					bodyInsetLeft: el.textStyle?.bodyInsetLeft ?? 9.6,
					bodyInsetRight: el.textStyle?.bodyInsetRight ?? 9.6,
					bodyInsetTop: el.textStyle?.bodyInsetTop ?? 4.8,
					bodyInsetBottom: el.textStyle?.bodyInsetBottom ?? 4.8,
				}
			: el.textStyle;
	const direction = style?.textDirection;
	const sideways =
		direction === 'vertical' ||
		direction === 'vertical270' ||
		(direction === 'eaVert' && ![...text].some(isEastAsianChar));
	const reverse = direction === 'vertical270';
	const width = sideways ? el.height : el.width;
	const height = sideways ? el.width : el.height;
	if (sideways && style) {
		const { bodyInsetLeft, bodyInsetRight, bodyInsetTop, bodyInsetBottom } = style;
		style = {
			...style,
			bodyInsetLeft: (reverse ? bodyInsetBottom : bodyInsetTop) ?? 0,
			bodyInsetRight: (reverse ? bodyInsetTop : bodyInsetBottom) ?? 0,
			bodyInsetTop: (reverse ? bodyInsetLeft : bodyInsetRight) ?? 4,
			bodyInsetBottom: (reverse ? bodyInsetRight : bodyInsetLeft) ?? 4,
		};
	}
	const fontFamily = style?.fontFamily ?? defaults.defaultFontFamily;
	const fitted = defaults.physicalTextSize && style?.autoFitMode === 'normal';
	const baseFontSize = style?.fontSize ?? defaults.defaultFontSize;
	const color = style?.color ?? '#000000';
	const align = style?.align ?? 'left';
	const left = defaults.physicalTextSize ? (style?.bodyInsetLeft ?? 4) : 4;
	const right = defaults.physicalTextSize ? (style?.bodyInsetRight ?? 4) : 4;
	const lineSpacingReduction = fitted ? style?.autoFitLineSpacingReduction : undefined;
	const savedNormalFit = xmlHasChild(xmlPath(el.rawXml, 'p:txBody', 'a:bodyPr'), 'a:normAutofit');
	const renderedSegments = el.textSegments?.length
		? fieldText
			? el.textSegments.map((segment) =>
					segment.fieldType ? { ...segment, text: fieldText(segment) } : segment,
				)
			: el.textSegments
		: [{ text, style: style ?? {} }];
	const wrap = (fontScale: number) =>
		svgTextLines(
			svgCapsSegments(
				svgSymbolSegments(
					svgBulletSegments(
						svgScriptSegments(
							fontScale === 1
								? renderedSegments
								: renderedSegments.map((segment) =>
										segment.style.fontSize
											? {
													...segment,
													style: { ...segment.style, fontSize: segment.style.fontSize * fontScale },
												}
											: segment,
									),
							style,
							fontFamily,
						),
					),
					fontFamily,
					defaults.defaultFontFamily,
				),
				baseFontSize * fontScale,
			),
			style?.textWrap === 'none' ? Number.POSITIVE_INFINITY : Math.max(1, width - left - right),
			baseFontSize * fontScale,
			fontFamily,
			defaults.measureText,
		);
	const fontScale = fitted
		? (style?.autoFitFontScale ??
			(savedNormalFit
				? 1
				: fitSvgText(
						{
							boxHeight: height,
							defaultFontSize: baseFontSize,
							defaultFontFamily: fontFamily,
							bodyStyle: style,
							lineSpacingReduction,
						},
						wrap,
					)))
		: 1;
	const fontSize = baseFontSize * fontScale;
	const lines = wrap(fontScale);

	// Determine x anchor based on alignment
	let textAnchor = 'start';
	let textX = left;
	if (align === 'center') {
		textAnchor = 'middle';
		textX = (width + left - right) / 2;
	} else if (align === 'right') {
		textAnchor = 'end';
		textX = width - right;
	}

	if (lines.some((line) => line.length > 0)) {
		const baselines = defaults.physicalTextSize
			? svgTextBaselines(lines, {
					boxHeight: height,
					defaultFontSize: fontSize,
					defaultFontFamily: fontFamily,
					bodyStyle: style,
					lineSpacingReduction,
				})
			: undefined;
		// Render rich text with tspan per segment
		const parts: string[] = [];
		parts.push(
			`<text${attrs({
				x: textX,
				'text-anchor': textAnchor,
				'font-family': fontFamily,
				'font-size': fontSize,
				fill: color,
			})}>`,
		);

		for (const [index, line] of lines.entries()) {
			const first = line[0];
			const paragraph = first?.style;
			const margin =
				first?.paragraphProperties?.paragraphMarginLeft ?? paragraph?.paragraphMarginLeft ?? 0;
			const indent = first?.paragraphProperties?.paragraphIndent ?? paragraph?.paragraphIndent ?? 0;
			const positionedBullet =
				defaults.physicalTextSize &&
				align === 'left' &&
				indent !== 0 &&
				!!first?.bulletInfo?.char &&
				!first.bulletInfo.none &&
				line.length > 1;
			const lineX =
				defaults.physicalTextSize && align === 'left'
					? textX + (positionedBullet ? Math.max(0, margin + Math.min(0, indent)) : margin)
					: textX;
			for (const [runIndex, seg] of line.entries()) {
				const segStyle = seg.style;
				const segAttrs: Record<string, string | number | undefined> = {};

				if (runIndex === 0) {
					segAttrs.x = lineX;
					if (baselines) segAttrs.y = baselines[index];
					else segAttrs.dy = (segStyle.fontSize ?? fontSize) * POWERPOINT_SINGLE_LINE_PITCH;
				}
				if (runIndex === 1 && positionedBullet) {
					segAttrs.x = textX + (margin > 0 && indent < 0 ? margin : margin + Math.abs(indent));
				}

				if (segStyle.fontFamily && segStyle.fontFamily !== fontFamily) {
					segAttrs['font-family'] = segStyle.fontFamily;
				}
				if (segStyle.fontSize && segStyle.fontSize !== fontSize) {
					segAttrs['font-size'] = segStyle.fontSize;
				}
				if (segStyle.color && segStyle.color !== color) {
					segAttrs.fill = segStyle.color;
				}
				if (segStyle.bold) {
					segAttrs['font-weight'] = 'bold';
				}
				if (segStyle.italic) {
					segAttrs['font-style'] = 'italic';
				}
				if (segStyle.underline) {
					segAttrs['text-decoration'] = 'underline';
				}
				if (defaults.physicalTextSize) {
					const target = segStyle.hyperlinkTargetSlideIndex;
					segAttrs['data-pdf-text-link'] =
						target !== undefined
							? `ppaction://hlinksldjump?slideIndex=${target}`
							: segStyle.hyperlink;
					if (
						segAttrs['data-pdf-text-link'] &&
						defaults.hyperlinkColor &&
						!segStyle.authoredRunStyle?.color &&
						!segStyle.hyperlinkExtensionXml
					) {
						segAttrs.fill = defaults.hyperlinkColor;
						segAttrs['text-decoration'] = 'underline';
					}
				}

				const runText = positionedBullet && runIndex === 0 ? seg.text.trimEnd() : seg.text;
				const advance = defaults.substituteTextWidth?.(runText, {
					family: segStyle.fontFamily ?? fontFamily,
					size: segStyle.fontSize ?? fontSize,
					bold: !!segStyle.bold,
					italic: !!segStyle.italic,
				});
				if (advance !== undefined && advance > 0) {
					segAttrs.textLength = advance;
					segAttrs.lengthAdjust = 'spacingAndGlyphs';
				}
				parts.push(`<tspan${attrs(segAttrs)}>${escXml(runText)}</tspan>`);
			}
		}

		parts.push(`</text>`);
		const markup = parts.join('');
		if (!sideways) return markup;
		const transform = reverse
			? `translate(0 ${el.height}) rotate(-90)`
			: `translate(${el.width} 0) rotate(90)`;
		return `<g transform="${transform}">${markup}</g>`;
	}

	return '';
}

function renderShapeBody(el: PptxElement, ctx: RenderContext): string {
	if (el.type !== 'shape' && el.type !== 'text') {
		return '';
	}

	const shapeStyle = 'shapeStyle' in el ? el.shapeStyle : undefined;
	const shapeType = 'shapeType' in el ? el.shapeType : undefined;
	const fillColor = shapeStyle?.fillColor ?? 'none';
	const strokeColor = shapeStyle?.strokeColor ?? 'none';
	const strokeWidth = shapeStyle?.strokeWidth ?? (strokeColor !== 'none' ? 1 : 0);
	const fillMode = shapeStyle?.fillMode;

	// Determine fill value
	let fill = fillColor;
	if (fillMode === 'none') {
		fill = 'none';
	} else if (
		fillMode === 'gradient' &&
		(shapeStyle?.fillGradientStops?.length || shapeStyle?.fillGradient)
	) {
		const gradUrl = shapeStyle.fillGradientStops?.length
			? registerGradient(ctx, {
					type: shapeStyle.fillGradientType,
					angle: shapeStyle.fillGradientAngle,
					stops: shapeStyle.fillGradientStops,
				})
			: shapeStyle.fillGradient
				? (() => {
						const parsed = parseCssGradientSpec(shapeStyle.fillGradient);
						return parsed ? registerGradient(ctx, parsed) : undefined;
					})()
				: undefined;
		fill = gradUrl ?? shapeStyle.fillGradientStops?.[0]?.color ?? fillColor;
	}

	const fillOpacity = shapeStyle?.fillOpacity;
	const strokeOpacity = shapeStyle?.strokeOpacity;
	const dashArray = strokeDashArray(shapeStyle?.strokeDash, strokeWidth);

	const commonAttrs: Record<string, string | number | undefined> = {
		fill,
		stroke: strokeColor,
		'stroke-width': strokeWidth || undefined,
		'stroke-dasharray': dashArray,
		'stroke-linejoin': shapeStyle?.lineJoin,
		'fill-opacity': fillOpacity !== undefined ? fillOpacity : undefined,
		'stroke-opacity': strokeOpacity !== undefined ? strokeOpacity : undefined,
	};

	if ('customGeometryPaths' in el && el.customGeometryPaths?.length) {
		return customGeometryPathsInPixels(el.customGeometryPaths, el.width, el.height)
			.map(
				({ d, fillMode: pathFill, stroke: hasStroke }) =>
					`<path${attrs({ ...commonAttrs, d, fill: pathFill === 'none' ? 'none' : fill, stroke: hasStroke === false ? 'none' : strokeColor })} />`,
			)
			.join('');
	}

	// Check for custom path data
	const pathData = 'pathData' in el ? (el as { pathData?: string }).pathData : undefined;
	if (pathData) {
		return `<path${attrs({ ...commonAttrs, d: pathData })} />`;
	}

	switch (shapeType) {
		case 'ellipse':
		case 'oval':
			return `<ellipse${attrs({
				...commonAttrs,
				cx: el.width / 2,
				cy: el.height / 2,
				rx: el.width / 2,
				ry: el.height / 2,
			})} />`;

		case 'triangle':
		case 'isoTriangle': {
			const triangle =
				el.shapeAdjustments?.adj !== undefined
					? evaluatePresetShape('triangle', el.width, el.height, el.shapeAdjustments)
					: undefined;
			if (triangle?.paths[0]) return `<path${attrs({ ...commonAttrs, d: triangle.paths[0].d })} />`;
			return `<polygon${attrs({
				...commonAttrs,
				points: `${el.width / 2},0 ${el.width},${el.height} 0,${el.height}`,
			})} />`;
		}

		case 'diamond':
			return `<polygon${attrs({
				...commonAttrs,
				points: `${el.width / 2},0 ${el.width},${el.height / 2} ${el.width / 2},${el.height} 0,${el.height / 2}`,
			})} />`;

		case 'roundRect': {
			const adj = 'shapeAdjustments' in el ? el.shapeAdjustments?.adj : undefined;
			const ratio = adj !== undefined ? Math.max(0, Math.min(0.5, adj / 100_000)) : 0.1;
			return `<rect${attrs({
				...commonAttrs,
				width: el.width,
				height: el.height,
				rx: Math.min(el.width, el.height) * ratio,
			})} />`;
		}

		case undefined:
		case '':
		case 'rect':
			return `<rect${attrs({
				...commonAttrs,
				width: el.width,
				height: el.height,
			})} />`;

		default: {
			const adjustments = 'shapeAdjustments' in el ? el.shapeAdjustments : undefined;
			const evaluated = evaluatePresetShape(shapeType, el.width, el.height, adjustments);
			if (evaluated?.paths.length) {
				return evaluated.paths
					.map(
						({ d, fill: pathFill, stroke: hasStroke }) =>
							`<path${attrs({
								...commonAttrs,
								fill: pathFill === 'none' ? 'none' : commonAttrs.fill,
								stroke: hasStroke === false ? 'none' : commonAttrs.stroke,
								d,
							})} />`,
					)
					.join('');
			}
			return `<rect${attrs({
				...commonAttrs,
				width: el.width,
				height: el.height,
			})} />`;
		}
	}
}

function pictureClipPath(el: Extract<PptxElement, { type: 'image' | 'picture' }>): string {
	if (el.customGeometryPaths?.length) {
		return customGeometryPathsInPixels(el.customGeometryPaths, el.width, el.height)
			.filter((path) => path.fillMode !== 'none')
			.map((path) => path.d)
			.join(' ');
	}
	const authored = el.shapeType?.trim();
	const preset =
		authored && !/^rect$/i.test(authored) ? authored : presetGeometryForCropShape(el.cropShape);
	if (!preset) return '';
	const geometry = evaluatePresetShape(
		/^oval$/i.test(preset) ? 'ellipse' : preset,
		el.width,
		el.height,
		el.shapeAdjustments,
	);
	return (
		geometry?.paths
			.filter((path) => path.fill !== 'none')
			.map((path) => path.d)
			.join(' ') ?? ''
	);
}

function renderImageElement(
	el: Extract<PptxElement, { type: 'image' | 'picture' }>,
	ctx: RenderContext,
	onPlaceholder: SvgExportOptions['onPlaceholder'],
): string {
	const imageData = el.imageData;
	if (!imageData) {
		onPlaceholder?.(el.type);
		// No image data: render placeholder
		return (
			`<rect${attrs({ width: el.width, height: el.height, fill: '#E0E0E0', stroke: '#999', 'stroke-width': 1 })} />` +
			`<text${attrs({ x: el.width / 2, y: el.height / 2, 'text-anchor': 'middle', 'font-size': 12, fill: '#666' })}>image</text>`
		);
	}

	// Translate any blip-side image effects into an SVG <filter> so the
	// renderer matches what's parsed in PptxImageEffects (alpha primitives,
	// duotone, hsl/lum, brightness/contrast, blur, etc.).
	const { effects, opacity } = splitImageEffectsOpacity(el.imageEffects);
	const filter = effects ? buildImageEffectsFilter(effects, registerFilter(ctx, el)) : null;
	const filterAttr = filter ? ` filter="url(#${filter.filterId})"` : '';
	if (filter) {
		ctx.defs.push(filter.defsXml);
	}

	const image = `<image${attrs({
		width: el.width,
		height: el.height,
		preserveAspectRatio: 'none',
		opacity: opacity !== undefined && opacity < 1 ? opacity : undefined,
	})} href="${escXml(imageData)}"${filterAttr} />`;
	const cropped = wrapSvgImageCrop(el, image);
	const clip = pictureClipPath(el);
	if (!clip) return cropped;
	const id = `picture-clip-${ctx.slideIndex}-${ctx.pictureClipCounter++}`;
	ctx.defs.push(`<clipPath id="${id}"><path d="${escXml(clip)}" /></clipPath>`);
	return `<g clip-path="url(#${id})">${cropped}</g>`;
}

function registerFilter(ctx: RenderContext, el: PptxElement): string {
	// Stable id derived from the slide-local element index so filters dedupe
	// across re-renders without colliding across slides.
	const i = ctx.filterCounter++;
	void el;
	return `${ctx.slideIndex}-${i}`;
}

function renderConnector(el: PptxElement, ctx: RenderContext): string {
	if (el.type !== 'connector') {
		return '';
	}

	const shapeStyle = el.shapeStyle;
	const strokeColor = shapeStyle?.strokeColor ?? '#000000';
	const strokeWidth = shapeStyle?.strokeWidth ?? 1;

	let markerStart: string | undefined;
	let markerEnd: string | undefined;

	if (shapeStyle?.connectorStartArrow && shapeStyle.connectorStartArrow !== 'none') {
		const id = getOrCreateArrowMarker(ctx, strokeColor);
		markerStart = `url(#${id})`;
	}
	if (shapeStyle?.connectorEndArrow && shapeStyle.connectorEndArrow !== 'none') {
		const id = getOrCreateArrowMarker(ctx, strokeColor);
		markerEnd = `url(#${id})`;
	}

	const shapeType = el.shapeType;
	if (shapeType && shapeType !== 'line' && shapeType !== 'straightConnector1') {
		const evaluated = evaluatePresetShape(shapeType, el.width, el.height, el.shapeAdjustments);
		if (evaluated?.paths.length) {
			return evaluated.paths
				.map(
					({ d }) =>
						`<path${attrs({
							fill: 'none',
							stroke: strokeColor,
							'stroke-width': strokeWidth,
							'stroke-dasharray': strokeDashArray(shapeStyle?.strokeDash, strokeWidth),
							'stroke-linejoin': shapeStyle?.lineJoin,
							'stroke-opacity': shapeStyle?.strokeOpacity,
							'marker-start': markerStart,
							'marker-end': markerEnd,
							d,
						})} />`,
				)
				.join('');
		}
	}

	return `<line${attrs({
		x1: 0,
		y1: 0,
		x2: el.width,
		y2: el.height,
		stroke: strokeColor,
		'stroke-width': strokeWidth,
		'stroke-dasharray': strokeDashArray(shapeStyle?.strokeDash, strokeWidth),
		'stroke-linejoin': shapeStyle?.lineJoin,
		'stroke-opacity': shapeStyle?.strokeOpacity,
		'marker-start': markerStart,
		'marker-end': markerEnd,
	})} />`;
}

function renderTable(el: PptxElement, defaults: ReturnType<typeof resolveDefaults>): string {
	if (el.type !== 'table') {
		return '';
	}

	const tableData = el.tableData;
	if (!tableData || !tableData.rows.length) {
		return `<rect${attrs({ width: el.width, height: el.height, fill: '#F0F0F0', stroke: '#CCC', 'stroke-width': 1 })} />`;
	}

	const cols = tableData.columnWidths;
	const numRows = tableData.rows.length;
	const rowHeight = el.height / numRows;

	const parts: string[] = [];
	let yOffset = 0;

	for (let ri = 0; ri < tableData.rows.length; ri++) {
		const row = at(tableData.rows, ri);
		const h = row.height ?? rowHeight;
		let xOffset = 0;

		for (let ci = 0; ci < row.cells.length; ci++) {
			const cell = at(row.cells, ci);
			const colWidth = (cols[ci] ?? 1 / row.cells.length) * el.width;
			if (cell.vMerge || cell.hMerge) {
				xOffset += colWidth;
				continue;
			}

			const spanCols = Math.max(1, cell.gridSpan ?? 1);
			const colCount = Math.max(cols.length, row.cells.length);
			let cellWidth = 0;
			for (let c = 0; c < spanCols; c++) {
				cellWidth += (cols[ci + c] ?? cols[ci] ?? 1 / colCount) * el.width;
			}
			const spanRows = Math.max(1, cell.rowSpan ?? 1);
			let cellHeight = 0;
			for (let r = 0; r < spanRows && ri + r < tableData.rows.length; r++) {
				cellHeight += tableData.rows[ri + r]?.height ?? rowHeight;
			}
			const bgColor = cell.style?.backgroundColor ?? 'none';
			const borderColor = cell.style?.borderColor ?? '#CCCCCC';
			const textColor = cell.style?.color ?? '#000000';
			// Table-cell sizes are stored in points, while the SVG viewBox uses CSS pixels.
			const fontSizePoints =
				cell.style?.fontSize ??
				(defaults.physicalTextSize ? tableData.defaultCellFontSize : undefined);
			const fontSize =
				fontSizePoints === undefined ? defaults.defaultFontSize : fontSizePoints * (96 / 72);
			const bold = cell.style?.bold;
			const cs = cell.style;
			const hasPerSideBorders =
				cs !== undefined &&
				(cs.borderTopColor !== undefined ||
					cs.borderBottomColor !== undefined ||
					cs.borderLeftColor !== undefined ||
					cs.borderRightColor !== undefined ||
					cs.borderTopWidth !== undefined ||
					cs.borderBottomWidth !== undefined ||
					cs.borderLeftWidth !== undefined ||
					cs.borderRightWidth !== undefined);

			if (hasPerSideBorders) {
				if (bgColor !== 'none') {
					parts.push(
						`<rect${attrs({
							x: xOffset,
							y: yOffset,
							width: cellWidth,
							height: cellHeight,
							fill: bgColor,
							stroke: 'none',
						})} />`,
					);
				}
				const sides: Array<{
					x1: number;
					y1: number;
					x2: number;
					y2: number;
					color: string | undefined;
					width: number | undefined;
					dash: string | undefined;
				}> = [
					{
						x1: xOffset,
						y1: yOffset,
						x2: xOffset + cellWidth,
						y2: yOffset,
						color: cs.borderTopColor,
						width: cs.borderTopWidth,
						dash: cs.borderTopDash,
					},
					{
						x1: xOffset,
						y1: yOffset + cellHeight,
						x2: xOffset + cellWidth,
						y2: yOffset + cellHeight,
						color: cs.borderBottomColor,
						width: cs.borderBottomWidth,
						dash: cs.borderBottomDash,
					},
					{
						x1: xOffset,
						y1: yOffset,
						x2: xOffset,
						y2: yOffset + cellHeight,
						color: cs.borderLeftColor,
						width: cs.borderLeftWidth,
						dash: cs.borderLeftDash,
					},
					{
						x1: xOffset + cellWidth,
						y1: yOffset,
						x2: xOffset + cellWidth,
						y2: yOffset + cellHeight,
						color: cs.borderRightColor,
						width: cs.borderRightWidth,
						dash: cs.borderRightDash,
					},
				];
				for (const side of sides) {
					const w = side.width ?? (side.color && side.color !== 'none' ? 1 : 0);
					const c = side.color ?? (w > 0 ? borderColor : 'none');
					if (w > 0 && c !== 'none' && c !== 'transparent') {
						parts.push(
							`<line${attrs({
								x1: side.x1,
								y1: side.y1,
								x2: side.x2,
								y2: side.y2,
								stroke: c,
								'stroke-width': w,
								'stroke-dasharray': strokeDashArray(side.dash, w),
							})} />`,
						);
					}
				}
			} else {
				parts.push(
					`<rect${attrs({
						x: xOffset,
						y: yOffset,
						width: cellWidth,
						height: cellHeight,
						fill: bgColor,
						stroke: borderColor,
						'stroke-width': 0.5,
					})} />`,
				);
			}

			if (defaults.physicalTextSize && (cell.text || cell.textSegments?.length)) {
				const style: TextStyle = {
					fontSize,
					fontFamily: cell.style?.fontFamily ?? defaults.defaultFontFamily,
					color: textColor,
					bold,
					italic: cell.style?.italic,
					align: cell.style?.align,
					...(cell.style?.vAlign && { vAlign: cell.style.vAlign }),
					bodyInsetLeft: cell.style?.marginLeft ?? 9.6,
					bodyInsetRight: cell.style?.marginRight ?? 9.6,
					bodyInsetTop: cell.style?.marginTop ?? 4.8,
					bodyInsetBottom: cell.style?.marginBottom ?? 4.8,
				};
				const content = renderText(
					{
						type: 'text',
						id: el.id,
						x: 0,
						y: 0,
						width: cellWidth,
						height: cellHeight,
						text: cell.text,
						textStyle: style,
						textSegments: cell.textSegments?.map((segment) => ({
							...segment,
							style: { ...style, ...segment.style },
						})),
					},
					defaults,
				);
				parts.push(`<g transform="translate(${xOffset} ${yOffset})">${content}</g>`);
			} else if (cell.text) {
				parts.push(
					`<text${attrs({
						x: xOffset + 4,
						y: yOffset + cellHeight / 2,
						'dominant-baseline': 'central',
						'font-family': defaults.defaultFontFamily,
						'font-size': fontSize,
						fill: textColor,
						'font-weight': bold ? 'bold' : undefined,
					})}>${escXml(cell.text)}</text>`,
				);
			}

			xOffset += colWidth;
		}

		yOffset += h;
	}

	return parts.join('');
}

function renderGroup(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	if (el.type !== 'group') {
		return '';
	}

	const parts: string[] = [];
	for (const child of el.children) {
		parts.push(renderElement(child, defaults, ctx));
	}
	return parts.join('');
}

function renderInk(el: PptxElement): string {
	if (el.type !== 'ink') {
		return '';
	}

	const parts: string[] = [];
	for (let i = 0; i < el.inkPaths.length; i++) {
		const path = el.inkPaths[i];
		const color = el.inkColors?.[i] ?? '#000000';
		const width = el.inkWidths?.[i] ?? 1;
		const opacity = el.inkOpacities?.[i];
		parts.push(
			`<path${attrs({
				d: path,
				fill: 'none',
				stroke: color,
				'stroke-width': width,
				'stroke-opacity': opacity,
				'stroke-linecap': 'round',
			})} />`,
		);
	}
	return parts.join('');
}

function renderPlaceholder(el: PptxElement): string {
	return (
		`<rect${attrs({
			width: el.width,
			height: el.height,
			fill: '#F5F5F5',
			stroke: '#CCCCCC',
			'stroke-width': 1,
			'stroke-dasharray': '4 2',
		})} />` +
		`<text${attrs({
			x: el.width / 2,
			y: el.height / 2,
			'text-anchor': 'middle',
			'dominant-baseline': 'central',
			'font-family': 'Arial',
			'font-size': 11,
			fill: '#999999',
		})}>${escXml(el.type)}</text>`
	);
}

// ────────────────────────────────────────────────────────────────────
// Core element dispatcher
// ────────────────────────────────────────────────────────────────────

function renderElement(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	if (el.hidden) {
		return '';
	}

	if (defaults.physicalTextSize && el.type !== 'group') {
		const exact = (pixel: number, emu: number | undefined) =>
			emu !== undefined &&
			pixel === Math.round(pixel) &&
			isXfrmEmuUnchanged(pixel, emu, EMU_PER_PIXEL)
				? emu / EMU_PER_PIXEL
				: pixel;
		el = {
			...el,
			x: exact(el.x, el.xEmu),
			y: exact(el.y, el.yEmu),
			width: exact(el.width, el.widthEmu),
			height: exact(el.height, el.heightEmu),
		};
	}
	const transform = renderTransform(el);
	const opacity = el.opacity;
	let inner: string | null = '';

	switch (el.type) {
		case 'text':
			inner = renderShapeBody(el, ctx) + renderText(el, defaults);
			break;

		case 'shape':
			inner = renderShapeBody(el, ctx) + renderText(el, defaults);
			break;

		case 'connector':
			inner = renderConnector(el, ctx);
			break;

		case 'image':
		case 'picture':
			inner = renderImageElement(el, ctx, defaults.onPlaceholder);
			break;

		case 'table':
			inner = renderTable(el, defaults);
			break;

		case 'group':
			inner = renderGroup(el, defaults, ctx);
			break;

		case 'ink':
			inner = renderInk(el);
			break;

		case 'chart':
			inner = defaults.chartSvg?.(el) ?? renderChartSvg(el);
			break;

		case 'smartArt':
			inner = renderSmartArtSvg(
				el,
				defaults.defaultFontFamily,
				`smartart-${registerFilter(ctx, el)}`,
				{
					measureText: defaults.wrapSmartArtLabels ? defaults.measureText : undefined,
					substituteTextWidth: defaults.substituteTextWidth,
				},
			);
			break;

		case 'ole':
			inner = renderOlePreviewSvg(el);
			break;

		case 'media':
			inner = renderMediaPreviewSvg(el);
			break;

		case 'model3d':
			inner = renderModel3DPreviewSvg(el);
			break;

		case 'contentPart':
			inner = renderContentPartSvg(el);
			break;

		case 'zoom':
			inner = renderZoomPreviewSvg(el);
			break;

		case 'unknown':
			inner = null;
			break;
	}

	if (inner === null) {
		defaults.onPlaceholder?.(el.type);
		inner = renderPlaceholder(el);
	}
	if (!inner) {
		return '';
	}

	return `<g${attrs({
		transform,
		opacity: opacity !== undefined && opacity < 1 ? opacity : undefined,
	})}>${inner}</g>`;
}

// ────────────────────────────────────────────────────────────────────
// Background
// ────────────────────────────────────────────────────────────────────

function renderBackground(
	slide: PptxSlide,
	width: number,
	height: number,
	ctx: RenderContext,
): string {
	if (slide.backgroundImage) {
		return (
			`<rect${attrs({ width, height, fill: '#FFFFFF' })} />` +
			`<image${attrs({
				width,
				height,
				opacity: splitImageEffectsOpacity(slide.backgroundImageProperties?.imageEffects).opacity,
				preserveAspectRatio: 'xMidYMid slice',
			})} href="${escXml(slide.backgroundImage)}" />`
		);
	}

	const bgGradFill = slide.backgroundGradientFill;
	if (bgGradFill?.fillGradientStops?.length) {
		const url = registerGradient(ctx, {
			type: bgGradFill.fillGradientType,
			angle: bgGradFill.fillGradientAngle,
			stops: bgGradFill.fillGradientStops,
		});
		if (url) return `<rect${attrs({ width, height, fill: url })} />`;
	}
	if (slide.backgroundGradient) {
		const parsed = parseCssGradientSpec(slide.backgroundGradient);
		const url = parsed ? registerGradient(ctx, parsed) : undefined;
		if (url) return `<rect${attrs({ width, height, fill: url })} />`;
	}

	const fill = slide.backgroundColor ?? '#FFFFFF';
	return `<rect${attrs({ width, height, fill })} />`;
}

// ────────────────────────────────────────────────────────────────────
// Public API
// ────────────────────────────────────────────────────────────────────

/**
 * Pure-TypeScript SVG exporter for parsed PPTX data.
 *
 * Generates well-formed SVG XML strings without any DOM dependency.
 *
 * @example
 * ```ts
 * const svgs = SvgExporter.exportAll(pptxData);
 * for (const [i, svg] of svgs.entries()) {
 *   fs.writeFileSync(`slide_${i + 1}.svg`, svg);
 * }
 * ```
 */
export class SvgExporter {
	/**
	 * Export a single slide to an SVG XML string.
	 *
	 * @param slide  - The parsed slide.
	 * @param width  - SVG viewport width (pixels).
	 * @param height - SVG viewport height (pixels).
	 * @param options - Optional export settings.
	 * @returns A complete SVG document as a string.
	 */
	static exportSlide(
		slide: PptxSlide,
		width: number,
		height: number,
		options?: SvgExportOptions,
	): string {
		const defaults = resolveDefaults(options);
		// Slide.slideId / sequence-number not always present; use a hash of
		// elements length as a stable slide-local namespace for filter ids.
		const ctx = createRenderContext(slide.elements.length);

		const bodyParts: string[] = [];
		if (!options?.transparentBackground)
			bodyParts.push(renderBackground(slide, width, height, ctx));

		for (const el of slide.elements) {
			bodyParts.push(renderElement(el, defaults, ctx));
		}

		const defsBlock = ctx.defs.length ? `<defs>${ctx.defs.join('')}</defs>` : '';

		return `<svg${attrs({
			xmlns: SVG_NS,
			'xmlns:xlink': XLINK_NS,
			viewBox: `0 0 ${width} ${height}`,
			width,
			height,
		})}>${defsBlock}${bodyParts.join('')}</svg>`;
	}

	/**
	 * Export all (or selected) slides to SVG XML strings.
	 *
	 * @param data    - The fully parsed PPTX data. Data from a load with `slideIndices` is
	 *                  rejected, since `options.slideIndices` names deck positions; draw its
	 *                  slides with {@link SvgExporter.exportSlide}.
	 * @param options - Optional export settings.
	 * @returns An array of SVG strings (one per exported slide).
	 */
	static exportAll(data: PptxData, options?: SvgExportOptions): string[] {
		assertWholePresentation(data, 'export');
		const results: string[] = [];
		const includeHidden = options?.includeHidden ?? false;

		for (let i = 0; i < data.slides.length; i++) {
			// Optionally filter to specific indices
			if (options?.slideIndices && !options.slideIndices.includes(i)) {
				continue;
			}

			const slide = at(data.slides, i);

			// Skip hidden unless asked
			if (slide.hidden && !includeHidden) {
				continue;
			}

			results.push(SvgExporter.exportSlide(slide, data.width, data.height, options));
		}

		return results;
	}
}
