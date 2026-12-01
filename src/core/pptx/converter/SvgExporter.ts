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
import type { PptxSlide, PptxData } from '../core/types/presentation';
import type { TextSegment, TextStyle } from '../core/types/text';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import { wrapSvgImageCrop } from './svg-image-crop';
import { buildImageEffectsFilter, splitImageEffectsOpacity } from './svg-image-effects';
import { svgBulletSegments } from './svg-bullet-markers';
import { svgScriptSegments } from './svg-script-fonts';
import { svgCapsSegments } from './svg-caps-text';
import { svgSymbolSegments } from './svg-symbol-text';
import { fitSvgText, svgTextBaselines, svgTextLines, type SvgTextMeasurer } from './svg-text-lines';
import {
	renderChartSvg,
	renderContentPartSvg,
	renderMediaPreviewSvg,
	renderModel3DPreviewSvg,
	renderOlePreviewSvg,
	renderSmartArtSvg,
	renderZoomPreviewSvg,
} from './svg-rich-elements';
import { at } from '../../geometry/indexed';
import { EMU_PER_PIXEL } from '../../units/constants';
import { isXfrmEmuUnchanged } from '../core/utils/xfrm-emu-resolution';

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
}

function createRenderContext(slideIndex = 0): RenderContext {
	return {
		defs: [],
		markerCache: new Map(),
		markerIdCounter: 0,
		slideIndex,
		filterCounter: 0,
	};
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

	const style =
		defaults.physicalTextSize && el.rawXml?.['p:txBody']
			? {
					...el.textStyle,
					bodyInsetLeft: el.textStyle?.bodyInsetLeft ?? 9.6,
					bodyInsetRight: el.textStyle?.bodyInsetRight ?? 9.6,
					bodyInsetTop: el.textStyle?.bodyInsetTop ?? 4.8,
					bodyInsetBottom: el.textStyle?.bodyInsetBottom ?? 4.8,
				}
			: el.textStyle;
	const fontFamily = style?.fontFamily ?? defaults.defaultFontFamily;
	const fitted = defaults.physicalTextSize && style?.autoFitMode === 'normal';
	const baseFontSize = style?.fontSize ?? defaults.defaultFontSize;
	const color = style?.color ?? '#000000';
	const align = style?.align ?? 'left';
	const left = defaults.physicalTextSize ? (style?.bodyInsetLeft ?? 4) : 4;
	const right = defaults.physicalTextSize ? (style?.bodyInsetRight ?? 4) : 4;
	const spacingScale = fitted ? 1 - (style.autoFitLineSpacingReduction ?? 0) : 1;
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
			style?.textWrap === 'none' ? Number.POSITIVE_INFINITY : Math.max(1, el.width - left - right),
			baseFontSize * fontScale,
			fontFamily,
			defaults.measureText,
		);
	const fontScale = fitted
		? (style.autoFitFontScale ??
			fitSvgText(
				{
					boxHeight: el.height,
					defaultFontSize: baseFontSize,
					defaultFontFamily: fontFamily,
					bodyStyle: style,
					spacingScale,
				},
				wrap,
			))
		: 1;
	const fontSize = baseFontSize * fontScale;
	const lines = wrap(fontScale);

	// Determine x anchor based on alignment
	let textAnchor = 'start';
	let textX = left;
	if (align === 'center') {
		textAnchor = 'middle';
		textX = (el.width + left - right) / 2;
	} else if (align === 'right') {
		textAnchor = 'end';
		textX = el.width - right;
	}

	if (lines.some((line) => line.length > 0)) {
		const baselines = defaults.physicalTextSize
			? svgTextBaselines(lines, {
					boxHeight: el.height,
					defaultFontSize: fontSize,
					defaultFontFamily: fontFamily,
					bodyStyle: style,
					spacingScale,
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
			const paragraph = line[0]?.style;
			const lineX =
				defaults.physicalTextSize && align === 'left'
					? textX +
						(paragraph?.paragraphMarginLeft ?? 0) +
						(line[0]?.bulletInfo ? (paragraph?.paragraphIndent ?? 0) : 0)
					: textX;
			for (const [runIndex, seg] of line.entries()) {
				const segStyle = seg.style;
				const segAttrs: Record<string, string | number | undefined> = {};

				if (runIndex === 0) {
					segAttrs.x = lineX;
					if (baselines) segAttrs.y = baselines[index];
					else segAttrs.dy = (segStyle.fontSize ?? fontSize) * POWERPOINT_SINGLE_LINE_PITCH;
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

				parts.push(`<tspan${attrs(segAttrs)}>${escXml(seg.text)}</tspan>`);
			}
		}

		parts.push(`</text>`);
		return parts.join('');
	}

	return '';
}

function renderShapeBody(el: PptxElement): string {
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
	} else if (fillMode === 'gradient' && shapeStyle?.fillGradient) {
		// Fallback to first gradient stop or the gradient CSS (best effort)
		fill = shapeStyle.fillGradientStops?.[0]?.color ?? fillColor;
	}

	const fillOpacity = shapeStyle?.fillOpacity;
	const strokeOpacity = shapeStyle?.strokeOpacity;

	const commonAttrs: Record<string, string | number | undefined> = {
		fill,
		stroke: strokeColor,
		'stroke-width': strokeWidth || undefined,
		'fill-opacity': fillOpacity !== undefined ? fillOpacity : undefined,
		'stroke-opacity': strokeOpacity !== undefined ? strokeOpacity : undefined,
	};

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
		case 'isoTriangle':
			return `<polygon${attrs({
				...commonAttrs,
				points: `${el.width / 2},0 ${el.width},${el.height} 0,${el.height}`,
			})} />`;

		case 'diamond':
			return `<polygon${attrs({
				...commonAttrs,
				points: `${el.width / 2},0 ${el.width},${el.height / 2} ${el.width / 2},${el.height} 0,${el.height / 2}`,
			})} />`;

		default:
			// Default to rect (covers rect, roundRect, and any other shapes)
			return `<rect${attrs({
				...commonAttrs,
				width: el.width,
				height: el.height,
				rx: shapeType === 'roundRect' ? Math.min(el.width, el.height) * 0.1 : undefined,
			})} />`;
	}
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
	return wrapSvgImageCrop(el, image);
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

	return `<line${attrs({
		x1: 0,
		y1: 0,
		x2: el.width,
		y2: el.height,
		stroke: strokeColor,
		'stroke-width': strokeWidth,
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

	for (const row of tableData.rows) {
		const h = row.height ?? rowHeight;
		let xOffset = 0;

		for (let ci = 0; ci < row.cells.length; ci++) {
			const cell = at(row.cells, ci);
			if (cell.vMerge || cell.hMerge) {
				xOffset += (cols[ci] ?? 0) * el.width;
				continue;
			}

			const cellWidth = (cols[ci] ?? 1 / row.cells.length) * el.width * (cell.gridSpan ?? 1);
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

			parts.push(
				`<rect${attrs({
					x: xOffset,
					y: yOffset,
					width: cellWidth,
					height: h,
					fill: bgColor,
					stroke: borderColor,
					'stroke-width': 0.5,
				})} />`,
			);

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
						height: h,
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
						y: yOffset + h / 2,
						'dominant-baseline': 'central',
						'font-family': defaults.defaultFontFamily,
						'font-size': fontSize,
						fill: textColor,
						'font-weight': bold ? 'bold' : undefined,
					})}>${escXml(cell.text)}</text>`,
				);
			}

			xOffset += cellWidth;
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
			inner = renderShapeBody(el) + renderText(el, defaults);
			break;

		case 'shape':
			inner = renderShapeBody(el) + renderText(el, defaults);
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
				defaults.wrapSmartArtLabels ? defaults.measureText : undefined,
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

function renderBackground(slide: PptxSlide, width: number, height: number): string {
	if (slide.backgroundImage) {
		return (
			`<rect${attrs({ width, height, fill: '#FFFFFF' })} />` +
			`<image${attrs({
				width,
				height,
				preserveAspectRatio: 'xMidYMid slice',
			})} href="${escXml(slide.backgroundImage)}" />`
		);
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
		if (!options?.transparentBackground) bodyParts.push(renderBackground(slide, width, height));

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
