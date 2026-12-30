/**
 * Headless SVG exporter: converts parsed {@link PptxSlide} data to
 * SVG XML strings without requiring a browser DOM.
 *
 * All output is generated via string concatenation so the exporter
 * works in any JavaScript runtime (Node, Bun, Deno, Workers, etc.).
 *
 * @module converter/SvgExporter
 */

import { cellColorWithAlpha } from '../core/utils/table-cell-opacity';
import { tableCellSegmentsText } from '../core/core/runtime/table-cell-segments-xml';
import { tableCellRunSegments } from '../core/utils/table-cell-segments';
import type {
	ChartPptxElement,
	PptxElement,
	PptxElementWithShapeStyle,
} from '../core/types/elements';
import { assertWholePresentation } from '../core/core/runtime/slide-selection';
import { DEFAULT_TEXT_FONT_SIZE } from '../core/constants';
import { customGeometryPathsInPixels } from '../core/geometry/custom-geometry';
import type { PptxSlide, PptxData } from '../core/types/presentation';
import { cssFontFamily } from '../../text/css-font-family';
import type { ShapeStyle } from '../core/types/shape-style';
import type { ParsedTableStyleFill, PptxTableCell, PptxTableCellStyle } from '../core/types/table';
import type { TextSegment, TextStyle } from '../core/types/text';
import { POWERPOINT_SINGLE_LINE_PITCH } from '../core/utils/powerpoint-baseline';
import { textBodyTurnDegrees } from '../core/utils/text-body-rotation';
import { wrapSvgBackgroundImage, wrapSvgImageCrop } from './svg-image-crop';
import { svgBackgroundTilePattern, type SvgTileSize } from './svg-background-tile';
import { escapeSvgXml as escXml, svgAttributes as attrs, withSafeSvgValues } from './svg-xml';
import { buildImageEffectsFilter, splitImageEffectsOpacity } from './svg-image-effects';
import { svgBulletSegments } from './svg-bullet-markers';
import { svgScriptSegments } from './svg-script-fonts';
import { svgLineEndMarker } from './svg-line-ends';
import { svgPictureFill } from './svg-picture-fill';
import { svgTextPicture, type SvgTextPictures } from './svg-text-picture';
import {
	hasSvgCellBorders,
	svgCellDiagonals,
	svgTableCells,
	SvgTableEdges,
	type CellSpan,
} from './svg-table-cell';
import { svgTextArea } from './svg-text-area';
import {
	svgBaselineSegments,
	svgEquationSegments,
	type SvgEquationDrawing,
	type SvgEquationPainter,
	type SvgTextSegment,
} from './svg-text-runs';
import { renderSvgEnvelope } from './svg-text-envelope';
import { renderSvgWarp, supportsSvgWarp } from './svg-text-warp';
import { svgCapsSegments } from './svg-caps-text';
import { svgSymbolSegments } from './svg-symbol-text';
import {
	fitSvgText,
	measureSvgTextRun,
	svgTextHeight,
	svgCharacterSpacing,
	placeSvgTextLines,
	svgTextColumnCount,
	svgTextLines,
	type SvgTextMeasurer,
	type SvgTextWidthOverride,
} from './svg-text-lines';
import type { markLineDirections } from './svg-line-direction';
import type { drawPlacedLine } from './svg-placed-line';
import type { SvgVerticalText } from './svg-vertical-text';
import { layoutSvgParagraphs, type SvgPhysicalTextLine } from './svg-text-paragraphs';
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
import { isTiledPicture } from '../../geometry/picture-tile';
import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import { getRoundRectRadiusPx, getShapeType } from '../core/geometry/shape-geometry';
import { getPatternTile } from '../../drawingml/preset-pattern-tile';
import type { SvgWarningKind } from './svg-unpainted';
import type { SvgEffects } from './svg-effects';
import type { SvgObjects } from './svg-objects';
import { svgShadowOffset } from './svg-shadow-offset';
import { svgDropShadowElement } from '../../drawingml/drawing-shadow';
import { EMU_PER_PIXEL } from '../../units/constants';
import { finiteNumberText } from '../../units/finite';
import { isEastAsianChar } from '../../text/east-asian';
import { isXfrmEmuUnchanged } from '../core/utils/xfrm-emu-resolution';
import { MAX_ELEMENT_DEPTH } from '../core/utils/flatten-elements';
import { presetGeometryForCropShape } from '../core/utils/crop-shape-geometry';
import { xmlHasChild, xmlPath } from '../core/utils/xml-access';

// ────────────────────────────────────────────────────────────────────
// Public options
// ────────────────────────────────────────────────────────────────────

/** Upper bounds for the markup of one slide. */
export interface SvgMarkupLimits {
	/** SVG elements. */
	elements: number;
	/** Characters, embedded pictures included. */
	characters: number;
}

/**
 * Options controlling SVG export behaviour.
 */
export interface SvgExportOptions {
	/** Include hidden slides when exporting all. Default `false`. */
	includeHidden?: boolean | undefined;
	/** Slide indices to export (0-based). If omitted, all slides are exported. */
	slideIndices?: number[] | undefined;
	/** Default font family when the element does not specify one. */
	defaultFontFamily?: string | undefined;
	/** Omit the slide background for a transparent Zoom preview. */
	transparentBackground?: boolean;
	/** The PDF writer places background picture tiles separately. */
	backgroundPictureTiling?: boolean;
	/** Knows the pictures of the PDF writer, whose tiled ones repeat only with this. */
	tileSize?: SvgTileSize;
	/** Default font size in CSS pixels when the element does not specify one. */
	defaultFontSize?: number | undefined;
	/** Optional host font metrics. Headless exports fall back to measured font tables. */
	measureText?: SvgTextMeasurer;
	/**
	 * Whether `measureText` knows the font the deck names, so that the text wraps where it did there.
	 * Default: whether it returns a finite number.
	 */
	knowsTextWidth?: (...args: Parameters<SvgTextMeasurer>) => boolean;
	/** Whether the output can draw a bullet with the requested native symbol font. */
	hasSymbolGlyph?: (family: string, character: string) => boolean;
	/** The authored advance to preserve when drawing a run with a substitute font. */
	substituteTextWidth?: SvgTextWidthOverride;
	/** Reflow SmartArt text in its authored frame when the host supplies the presentation fonts. */
	wrapSmartArtLabels?: boolean;
	/** Apply text box insets and shrink-to-fit for a physical-size export. */
	physicalTextSize?: boolean;
	/** Disable WordArt text paths and envelopes for consumers that only understand positioned text. */
	textPaths?: boolean;
	/** Theme colour for linked runs without an authored colour override. */
	hyperlinkColor?: string | undefined;
	/** Resolve an authored text field using the context of this slide. */
	fieldText?: (segment: TextSegment) => string;
	/** Supplies the chart's local SVG markup. An omitted result uses the default drawing. */
	chartSvg?: (element: ChartPptxElement) => string | undefined;
	/**
	 * The markup is for a browser, not for the PDF writer: text carries its line styles, lines keep
	 * their gradients, and link targets are left out. Default `false`.
	 */
	forBrowser?: boolean;
	/** CSS for underline and strike styles that `text-decoration` alone cannot name. */
	decorationStyle?: (style: TextStyle, underline: boolean) => string | undefined;
	/** Draws a line that holds highlights or equations. */
	placedLine?: typeof drawPlacedLine;
	/**
	 * Tells lines of right-to-left text what stands beside them (`svg-line-direction.ts`), loaded by
	 * the caller when a drawing has such text.
	 */
	markDirections?: typeof markLineDirections | undefined;
	/** Lays out East Asian vertical and stacked text; without it such text is drawn horizontally. */
	verticalText?: SvgVerticalText | undefined;
	/** Draws the effects of text, compound lines and picture bullets. */
	effects?: SvgEffects;
	/** Draws the effects around objects; without it only plain shadows of shapes are drawn. */
	objects?: SvgObjects | undefined;
	/** Asked while drawing: once it answers `true`, the remaining objects are left out. */
	outOfTime?: () => boolean;
	/**
	 * Draws an equation. Its stand-in text is written without this, `placedLine` or
	 * `physicalTextSize`.
	 */
	equation?: SvgEquationPainter;
	/** Leave out each object that would take the slide past these bounds, and report it. */
	limits?: SvgMarkupLimits;
	/**
	 * Receives the markup the slide took, counted as `limits` counts it, with what was drawn and
	 * then left out for being too large.
	 */
	onUsed?: (used: SvgMarkupLimits) => void;
	/**
	 * Tells two slides' paint and clip ids apart when both documents end up in one page. Text may
	 * hold ASCII letters, digits, `_` and `-`; any other character is a RangeError.
	 */
	idNamespace?: number | string;
	/** Reports what the drawing leaves out or simplifies, in words. The kind defaults to `missing`. */
	onUnpainted?: (what: string, kind?: SvgWarningKind) => void;
	/** Called with each visible element, groups included, before it is drawn. */
	onElement?: (element: PptxElement) => void;
	/** Reports any element whose drawing falls back to a placeholder. */
	onPlaceholder?: (kind: PptxElement['type']) => void;
}

// ────────────────────────────────────────────────────────────────────
// XML helpers
// ────────────────────────────────────────────────────────────────────

const SVG_NS = 'http://www.w3.org/2000/svg';
const XLINK_NS = 'http://www.w3.org/1999/xlink';

// ────────────────────────────────────────────────────────────────────
// Resolved defaults
// ────────────────────────────────────────────────────────────────────

// A drawn equation has to be placed in its line; otherwise its stand-in text is written.
function resolveDefaults(opts?: SvgExportOptions) {
	return {
		defaultFontFamily: opts?.defaultFontFamily ?? 'Arial',
		defaultFontSize:
			opts?.defaultFontSize ?? (opts?.physicalTextSize ? DEFAULT_TEXT_FONT_SIZE : 18),
		measureText: opts?.measureText,
		knowsTextWidth: opts?.knowsTextWidth,
		hasSymbolGlyph: opts?.hasSymbolGlyph,
		substituteTextWidth: opts?.substituteTextWidth,
		wrapSmartArtLabels: opts?.wrapSmartArtLabels === true,
		physicalTextSize: opts?.physicalTextSize === true,
		textPaths: opts?.textPaths !== false,
		hyperlinkColor: opts?.hyperlinkColor,
		forBrowser: opts?.forBrowser === true,
		tileSize: opts?.tileSize,
		equation: opts?.placedLine && opts.physicalTextSize ? opts.equation : undefined,
		decorationStyle: opts?.decorationStyle,
		placedLine: opts?.placedLine,
		markDirections: opts?.markDirections,
		verticalText: opts?.verticalText,
		effects: opts?.effects,
		objects: opts?.objects,
		outOfTime: opts?.outOfTime,
		fieldText: opts?.fieldText,
		chartSvg: opts?.chartSvg,
		onPlaceholder: opts?.onPlaceholder,
		onUnpainted: opts?.onUnpainted,
		onElement: opts?.onElement,
	};
}

// ────────────────────────────────────────────────────────────────────
// Per-export render context (markers, defs, counters)
// ────────────────────────────────────────────────────────────────────

interface RenderContext {
	defs: string[];
	/** color → markerId, so duplicate-colored arrows reuse one <marker> def. */
	markerCache: Map<string, string>;
	textPictures: SvgTextPictures;
	markerIdCounter: number;
	/** Tells the ids of two slides apart. */
	slideIndex: number | string;
	/** Counter for image-effects filter ids within a slide. */
	filterCounter: number;
	/** Counter for gradient def ids within a slide. */
	gradientCounter: number;
	patternCounter: number;
	pictureClipCounter: number;
	textPathCounter: number;
	effectCounter: number;
	/** Whether the enclosing groups flip their content an odd number of times. */
	mirrored: boolean;
	/** Markup the slide may take, and what it took. */
	limits: SvgMarkupLimits;
	used: SvgMarkupLimits;
	/** Markup that was drawn and then left out, so that refused objects cannot cost time for ever. */
	wasted: SvgMarkupLimits;
	/** What the second drawings of objects (their shadows and reflections) hold, by reference too. */
	copied: SvgMarkupLimits;
	/** The elements behind each reference. */
	copies: Map<string, number>;
	groupDepth: number;
}

function createRenderContext(slideIndex: number | string, limits?: SvgMarkupLimits): RenderContext {
	return {
		limits: limits ?? { elements: Infinity, characters: Infinity },
		used: { elements: 0, characters: 0 },
		wasted: { elements: 0, characters: 0 },
		copied: { elements: 0, characters: 0 },
		copies: new Map(),
		groupDepth: 0,
		defs: [],
		markerCache: new Map(),
		textPictures: { stretch: new Map(), tile: new Map() },
		markerIdCounter: 0,
		slideIndex,
		filterCounter: 0,
		gradientCounter: 0,
		patternCounter: 0,
		pictureClipCounter: 0,
		textPathCounter: 0,
		effectCounter: 0,
		mirrored: false,
	};
}

/** SVG elements in a piece of markup. */
function countElements(markup: string): number {
	let elements = 0;
	for (let at = markup.indexOf('<'); at !== -1; at = markup.indexOf('<', at + 1))
		if (markup[at + 1] !== '/') elements++;
	return elements;
}

/** Thrown while an object is drawn whose markup no longer fits on its slide. */
class MarkupLimitError extends Error {
	readonly drawn: SvgMarkupLimits;

	constructor(drawn: SvgMarkupLimits) {
		super('The markup limit of the slide is reached');
		this.drawn = drawn;
	}
}

/**
 * Charges an object's own markup and the definitions it added since `firstDef` to the slide.
 * @throws MarkupLimitError when they do not fit.
 */
function admitMarkup(ctx: RenderContext, markup: string, firstDef: number): void {
	const parts = [markup, ...ctx.defs.slice(firstDef)];
	let elements = 1;
	let characters = 0;
	for (const part of parts) {
		characters += part.length;
		elements += countElements(part);
	}
	if (
		ctx.used.elements + elements > ctx.limits.elements ||
		ctx.used.characters + characters > ctx.limits.characters
	)
		throw new MarkupLimitError({ elements, characters });
	ctx.used.elements += elements;
	ctx.used.characters += characters;
}

/** A tag with an attribute is never shorter. */
const SHORTEST_ELEMENT = 16;

/** Stops an object that holds many parts as soon as its markup outgrows what is left. */
class MarkupBudget {
	readonly #left: SvgMarkupLimits;
	readonly #spent = { elements: 0, characters: 0 };

	constructor({ limits, used, wasted }: RenderContext) {
		// Once the slide has thrown away as much as it may hold, nothing more is tried.
		const open = wasted.elements < limits.elements && wasted.characters < limits.characters;
		this.#left = {
			elements: open ? limits.elements - used.elements : 0,
			characters: open ? limits.characters - used.characters : 0,
		};
	}

	/** Refuses parts that cannot fit before any of them is drawn. */
	reserve(elements: number, characters = elements * SHORTEST_ELEMENT): void {
		if (elements > this.#left.elements || characters > this.#left.characters)
			throw new MarkupLimitError({ elements: 0, characters: 0 });
	}

	spend(markup: string): void {
		this.#spent.characters += markup.length;
		this.#spent.elements += countElements(markup);
		if (
			this.#spent.elements > this.#left.elements ||
			this.#spent.characters > this.#left.characters
		)
			throw new MarkupLimitError(this.#spent);
	}
}

/** Where the effects put their definitions, which are held to what the slide may still take. */
function effectHost(
	ctx: RenderContext,
	{
		onUnpainted,
		forBrowser,
	}: Pick<ReturnType<typeof resolveDefaults>, 'onUnpainted' | 'forBrowser'>,
) {
	const budget = new MarkupBudget(ctx);
	return {
		onUnpainted,
		budget,
		definitions: ctx.defs,
		literal: !forBrowser,
		twice: (markup: string) => drawTwice(ctx, markup, !forBrowser),
		define(markup: (id: string) => string, key?: string): string {
			const known = key && ctx.markerCache.get(key);
			if (known) return known;
			const id = `fx_${ctx.slideIndex}_${++ctx.effectCounter}`;
			const definition = markup(id);
			budget.spend(definition);
			ctx.defs.push(definition);
			if (key) ctx.markerCache.set(key, id);
			return id;
		},
	};
}

/** What the copies on one slide may hold together, whatever the caller allows. */
const COPY_LIMITS: SvgMarkupLimits = { elements: 20_000, characters: 128 * 1024 * 1024 };

/** A filter is a picture of its own to work out, which takes as long as this many elements. */
const FILTER_COST = 100;

/**
 * `markup` and a second drawing of it, by reference where the reader follows one. A browser draws
 * what is behind a reference again, so copies of copies count in full; `undefined` when the slide
 * has no room for that.
 */
function drawTwice(ctx: RenderContext, markup: string, literal: boolean) {
	let elements = countElements(markup) + FILTER_COST * (markup.split(' filter="').length - 1);
	for (const [, id] of markup.matchAll(/<use href="#(fx_[\w-]+)"/gu))
		elements += ctx.copies.get(id!) ?? 0;
	const { copied, used, limits } = ctx;
	const fits = (kind: keyof SvgMarkupLimits, more: number) =>
		copied[kind] + more <= Math.min(COPY_LIMITS[kind], limits[kind] - used[kind]);
	if (!fits('elements', elements) || !fits('characters', markup.length)) return undefined;
	copied.elements += elements;
	copied.characters += markup.length;
	if (literal) return { once: markup, again: markup };
	const id = `fx_${ctx.slideIndex}_${++ctx.effectCounter}`;
	ctx.copies.set(id, elements);
	return { once: `<g id="${id}">${markup}</g>`, again: `<use href="#${id}"/>` };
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
	ctx.defs.push(withSafeSvgValues(markup));
	return `url(#${id})`;
}

function registerPattern(
	ctx: RenderContext,
	preset: string,
	foreground = '#000000',
	background = '#FFFFFF',
): string | undefined {
	const tile = getPatternTile(preset, foreground, background);
	if (!tile) return undefined;
	const id = `patt_${ctx.slideIndex}_${++ctx.patternCounter}`;
	ctx.defs.push(
		`<pattern id="${id}" width="${tile.w}" height="${tile.h}" patternUnits="userSpaceOnUse" data-office-pattern="">${withSafeSvgValues(tile.inner)}</pattern>`,
	);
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

function strokeDashArray(
	dash: string | undefined,
	strokeWidth: number,
	custom?: ShapeStyle['customDashSegments'],
): string | undefined {
	if (custom?.length) {
		// Percentages of the line width, in thousandths of a percent.
		const units = custom.flatMap(({ dash, space }) => [dash / 100_000, space / 100_000]);
		if (!units.every((unit) => Number.isFinite(unit) && unit >= 0) || !units.some(Boolean))
			return undefined;
		return units.map((unit) => +(unit * strokeWidth).toFixed(2)).join(' ');
	}
	if (!dash || dash === 'solid') return undefined;
	const units = dashPatternUnits(dash);
	if (!units?.length) return undefined;
	const scale = Math.max(1, strokeWidth);
	return units.map((u) => +(u * scale).toFixed(2)).join(' ');
}

/**
 * The marker references for a line's ends. Markers are memoized in the render context so that decks
 * with hundreds of identical connectors only emit one `<marker>` def per look.
 */
function lineEndAttributes(
	ctx: RenderContext,
	style: ShapeStyle | undefined,
	line: { color: string; width: number },
): Record<string, string | undefined> {
	const marker = (
		type: ShapeStyle['connectorEndArrow'],
		width: ShapeStyle['connectorEndArrowWidth'],
		length: ShapeStyle['connectorEndArrowLength'],
	) => {
		if (!type || type === 'none' || !(line.width > 0) || line.color === 'none') return undefined;
		const opacity = style?.strokeOpacity;
		const key = JSON.stringify([type, width, length, line.color, line.width, opacity]);
		let id = ctx.markerCache.get(key);
		if (!id) {
			id = `arrow_${ctx.slideIndex}_${++ctx.markerIdCounter}`;
			ctx.defs.push(svgLineEndMarker(id, type, { width, length }, { ...line, opacity }));
			ctx.markerCache.set(key, id);
		}
		return `url(#${id})`;
	};
	return {
		'marker-start': marker(
			style?.connectorStartArrow,
			style?.connectorStartArrowWidth,
			style?.connectorStartArrowLength,
		),
		'marker-end': marker(
			style?.connectorEndArrow,
			style?.connectorEndArrowWidth,
			style?.connectorEndArrowLength,
		),
	};
}

const LINE_CAPS: ReadonlyMap<string, string> = new Map([
	['rnd', 'round'],
	['sq', 'square'],
]);

/** The stroke of a line or outline. Gradient lines need a reader that paints strokes with one. */
function strokeAttributes(
	style: ShapeStyle | undefined,
	color: string,
	width: number,
	{
		forBrowser,
		physicalTextSize,
	}: Pick<ReturnType<typeof resolveDefaults>, 'forBrowser' | 'physicalTextSize'>,
	ctx: RenderContext,
): Record<string, string | number | undefined> {
	const gradient =
		forBrowser && style?.strokeFillMode === 'gradient' && style.strokeGradientStops?.length
			? registerGradient(ctx, {
					type: style.strokeGradientType,
					angle: style.strokeGradientAngle,
					stops: style.strokeGradientStops,
				})
			: undefined;
	return {
		stroke: gradient ?? color,
		'stroke-width': width || undefined,
		'stroke-dasharray': strokeDashArray(style?.strokeDash, width, style?.customDashSegments),
		'stroke-linecap': LINE_CAPS.get(style?.lineCap ?? ''),
		// PowerPoint rounds the corners of a line that names no join.
		'stroke-linejoin': style?.lineJoin ?? (physicalTextSize ? 'round' : undefined),
		'stroke-opacity': style?.strokeOpacity,
	};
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

/** Whether the element's own flips mirror what it draws: one flip mirrors, two make a half turn. */
function mirrorsContent(el: PptxElement): boolean {
	const flipX = 'flipHorizontal' in el && !!el.flipHorizontal;
	const flipY = 'flipVertical' in el && !!el.flipVertical;
	return flipX !== flipY;
}

/** The horizontal centre of the shape's text rectangle (`a:rect`), without the body insets. */
function textRectCentre(el: PptxElement, defaults: ReturnType<typeof resolveDefaults>): number {
	const body = el.type === 'shape' || el.type === 'text' ? el.textStyle : undefined;
	// WordArt fills the shape's whole box, and the plain layout knows no text rectangle.
	const area = defaults.physicalTextSize && !body?.textWarpPreset ? svgTextArea(el) : undefined;
	return area ? (area.left + el.width - area.right) / 2 : el.width / 2;
}

/**
 * The text of a shape whose flips (its own and its groups') mirror it. PowerPoint never mirrors
 * the glyphs: a horizontal flip leaves them readable and a vertical flip turns the text by half a
 * turn. The text rectangle moves with the flipped geometry, but the left inset stays on the left
 * (`flipped-text.pptx`, whose insets differ), so the text is mirrored back about the centre of the
 * rectangle and not that of the shape or of the space between the insets.
 */
function renderUnmirroredText(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
) {
	const text = renderText(el, defaults, ctx);
	return text
		? `<g${attrs({ transform: `translate(${2 * textRectCentre(el, defaults)},0) scale(-1,1)` })}>${text}</g>`
		: '';
}

/**
 * The text of a shape as it lies in it: mirrored back where a flip mirrors it, then turned
 * (`a:bodyPr/@rot`) about the point the slides turn it about (`text-block-style.ts` in the UI).
 */
function renderShapeText(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	const mirrored = ctx.mirrored !== mirrorsContent(el);
	const text = mirrored ? renderUnmirroredText(el, defaults, ctx) : renderText(el, defaults, ctx);
	const turn = textBodyTurnDegrees(el);
	if (!text || !turn) return text;
	const centre = mirrored ? textRectCentre(el, defaults) : el.width / 2;
	return `<g${attrs({ transform: `rotate(${turn},${centre},${el.height / 2})` })}>${text}</g>`;
}

function renderText(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx?: RenderContext,
	/** Told how high the text is, its insets included, and a line of it, when it is horizontal. */
	onHeight?: (height: number, line: number) => void,
): string {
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
	const textArea = defaults.physicalTextSize ? svgTextArea(el) : undefined;
	if (textArea)
		style = {
			...style,
			bodyInsetLeft: (style?.bodyInsetLeft ?? 4) + textArea.left,
			bodyInsetRight: (style?.bodyInsetRight ?? 4) + textArea.right,
			bodyInsetTop: (style?.bodyInsetTop ?? 4) + textArea.top,
			bodyInsetBottom: (style?.bodyInsetBottom ?? 4) + textArea.bottom,
		};
	const direction = style?.textDirection;
	// WordArt glyphs lie along paths, which only turn as a whole.
	const vertical =
		defaults.physicalTextSize && !style?.textWarpPreset
			? defaults.verticalText?.(direction, defaults.measureText)
			: undefined;
	const measure = vertical ? vertical.measure : defaults.measureText;
	const sideways =
		!!vertical ||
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
	/** A browser without the font takes a similar one, not its own default serif. */
	const fontStack = (family: string) =>
		defaults.forBrowser && !family.includes(',') ? cssFontFamily(family) : family;
	const fitted = defaults.physicalTextSize && style?.autoFitMode === 'normal';
	const baseFontSize = style?.fontSize ?? defaults.defaultFontSize;
	const color = style?.color ?? '#000000';
	const align = style?.align ?? 'left';
	const left = defaults.physicalTextSize ? (style?.bodyInsetLeft ?? 4) : 4;
	const right = defaults.physicalTextSize ? (style?.bodyInsetRight ?? 4) : 4;
	// A degenerate shape (including a WordArt fallback) has no line to fit.
	// The 1 px layout minimum must not turn a word into a column of letters.
	const breakWords = width > 0;
	const lineSpacingReduction = fitted ? style?.autoFitLineSpacingReduction : undefined;
	const savedNormalFit = xmlHasChild(xmlPath(el.rawXml, 'p:txBody', 'a:bodyPr'), 'a:normAutofit');
	const renderedSegments: TextSegment[] = el.textSegments?.length
		? fieldText
			? el.textSegments.map((segment) =>
					segment.fieldType ? { ...segment, text: fieldText(segment) } : segment,
				)
			: el.textSegments
		: text
				.split(/\r\n|[\r\n]/u)
				.flatMap((value, index) => [
					...(index ? [{ text: '\n', style: style ?? {} }] : []),
					{ text: value, style: style ?? {} },
				]);
	const { equation, effects } = defaults;
	const host = ctx && effects && effectHost(ctx, defaults);
	const drawings = new Map<string, SvgEquationDrawing | undefined>();
	const drawEquation: SvgEquationPainter | undefined =
		equation &&
		((source, size, scale) => {
			// Fitting lays the same text out many times.
			const key = `${renderedSegments.findIndex((segment) => segment.equationXml === source)} ${size} ${scale}`;
			if (!drawings.has(key)) drawings.set(key, equation(source, size, scale));
			return drawings.get(key);
		});
	const prepare = (source: TextSegment[], fontScale: number) => {
		const segments =
			host && defaults.placedLine ? effects.pictureBullets(source, baseFontSize, host) : source;
		const drawn = svgCapsSegments(
			svgSymbolSegments(
				svgBulletSegments(
					svgScriptSegments(
						fontScale === 1
							? segments
							: segments.map((segment) =>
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
				defaults.hasSymbolGlyph,
			),
			baseFontSize * fontScale,
		);
		if (!defaults.physicalTextSize) return drawn;
		return svgBaselineSegments(
			svgEquationSegments(drawn, baseFontSize * fontScale, fontScale, drawEquation),
			baseFontSize * fontScale,
		);
	};
	const columns = defaults.physicalTextSize ? svgTextColumnCount(style) : 1;
	const spacing = style?.columnSpacing;
	const gap = spacing !== undefined && spacing > 0 && Number.isFinite(spacing) ? spacing : 0;
	const columnWidth = Math.max(1, (width - left - right - gap * (columns - 1)) / columns);
	// No direction marks in vertical text: one would take a place of its own among the characters.
	const physicalLines = (fontScale: number) =>
		layoutSvgParagraphs({
			segments: renderedSegments,
			prepare: (segments) => prepare(segments, fontScale),
			body: style,
			indents: el.paragraphIndents,
			left,
			right: columns > 1 ? left + columnWidth : width - right,
			fontFamily,
			fontSize: baseFontSize * fontScale,
			fontScale,
			measure,
			breakWords,
			stacked: vertical?.stacked,
			markDirections: vertical ? undefined : defaults.markDirections,
		});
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
							columns,
							pitch: vertical?.pitch,
						},
						physicalLines,
					)))
		: 1;
	const fontSize = baseFontSize * fontScale;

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

	// In right-to-left text the start of a line is its right end.
	const openText = (x: number | undefined, anchor: string, rtl = false, y?: number) =>
		`<text${attrs(
			{
				x,
				y,
				direction: rtl ? 'rtl' : undefined,
				'text-anchor': rtl && anchor !== 'middle' ? (anchor === 'start' ? 'end' : 'start') : anchor,
				'font-family': fontStack(fontFamily),
				'font-size': fontSize,
				fill: color,
			},
			true,
		)}>`;
	/** The theme's colour for a link whose run names no colour. */
	const linkColor = (run: TextStyle) =>
		(run.hyperlinkTargetSlideIndex !== undefined || run.hyperlink) &&
		!run.authoredRunStyle?.color &&
		!run.hyperlinkExtensionXml
			? defaults.hyperlinkColor
			: undefined;
	const span = (seg: TextSegment, lineStart = false, fittedWidth?: number, dy = 0) => {
		const segStyle = seg.style;
		const segAttrs: Record<string, string | number | undefined> = {};
		if (lineStart) {
			segAttrs.x = textX;
			segAttrs.dy = (segStyle.fontSize ?? fontSize) * POWERPOINT_SINGLE_LINE_PITCH;
		} else if (dy) segAttrs.dy = +dy.toFixed(4);
		segAttrs['letter-spacing'] = svgCharacterSpacing(segStyle) || undefined;

		if (segStyle.fontFamily && segStyle.fontFamily !== fontFamily) {
			segAttrs['font-family'] = fontStack(segStyle.fontFamily);
		}
		if (segStyle.fontSize && segStyle.fontSize !== fontSize) {
			segAttrs['font-size'] = segStyle.fontSize;
		}
		if (segStyle.color && segStyle.color !== color) {
			segAttrs.fill = segStyle.color;
		}
		if ((seg as SvgTextSegment).invisible) segAttrs.visibility = 'hidden';
		if (segStyle.bold) {
			segAttrs['font-weight'] = 'bold';
		}
		if (segStyle.italic) {
			segAttrs['font-style'] = 'italic';
		}
		let underline = segStyle.underline === true;
		if (defaults.physicalTextSize) {
			const target = segStyle.hyperlinkTargetSlideIndex;
			const link =
				target !== undefined ? `ppaction://hlinksldjump?slideIndex=${target}` : segStyle.hyperlink;
			if (!defaults.forBrowser) segAttrs['data-pdf-text-link'] = link;
			if (link && linkColor(segStyle)) {
				segAttrs.fill = defaults.hyperlinkColor;
				underline = !(seg as SvgTextSegment).cells;
			}
		}
		const singleStrike = segStyle.strikethrough === true && segStyle.strikeType !== 'dblStrike';
		if (underline)
			segAttrs['text-decoration'] = singleStrike ? 'underline line-through' : 'underline';
		else if (singleStrike) segAttrs['text-decoration'] = 'line-through';
		if (defaults.forBrowser) {
			segAttrs.style = defaults.decorationStyle?.(segStyle, underline);
			segAttrs['fill-opacity'] = segStyle.colorRef?.alpha;
			const stops = segStyle.textFillGradientStops;
			if (segStyle.textFillNone) segAttrs.fill = 'none';
			else if ((seg as SvgTextSegment).invisible) segAttrs.fill = undefined;
			else if (ctx && !stops?.length && segStyle.textFillPattern)
				segAttrs.fill =
					registerPattern(
						ctx,
						segStyle.textFillPattern,
						segStyle.textFillPatternForeground,
						segStyle.textFillPatternBackground,
					) ?? segAttrs.fill;
			else if (ctx && stops?.length)
				segAttrs.fill =
					registerGradient(ctx, {
						type: segStyle.textFillGradientType,
						angle: segStyle.textFillGradientAngle,
						stops,
					}) ?? segAttrs.fill;
			else if (ctx && segStyle.textFillBlipUrl)
				segAttrs.fill =
					svgTextPicture(segStyle, ctx.textPictures, effectHost(ctx, defaults).define) ??
					segAttrs.fill;
			if (segStyle.textOutlineColor || segStyle.textOutlineWidth) {
				segAttrs.stroke = segStyle.textOutlineColor ?? '#000000';
				segAttrs['stroke-width'] = segStyle.textOutlineWidth ?? 1;
			}
		}

		const { cells } = seg as SvgTextSegment;
		const advance =
			fittedWidth ??
			(cells ? undefined : defaults.substituteTextWidth)?.(seg.text, {
				family: segStyle.fontFamily ?? fontFamily,
				size: segStyle.fontSize ?? fontSize,
				bold: !!segStyle.bold,
				italic: !!segStyle.italic,
			});
		if (advance !== undefined && advance > 0) {
			segAttrs.textLength = advance;
			segAttrs.lengthAdjust = 'spacingAndGlyphs';
		}

		return (cells ?? [seg])
			.map((cell) => {
				if (cell !== seg) Object.assign(segAttrs, cell, { text: undefined });
				return `<tspan${attrs(segAttrs, true)}>${escXml(cell.text)}</tspan>`;
			})
			.join('');
	};
	const orient = (markup: string) => {
		if (!sideways || !markup) return markup;
		const transform = reverse
			? `translate(0 ${el.height}) rotate(-90)`
			: `translate(${el.width} 0) rotate(90)`;
		return `<g${attrs({ transform })}>${markup}</g>`;
	};
	/** WordArt glyphs lie along paths of their own, so its effects take the text as a whole. */
	const wordArt = (markup: string) =>
		orient(host ? effects.wordArt(markup, renderedSegments, { width, height }, host) : markup);
	if (ctx && defaults.textPaths && supportsSvgWarp(style, width, height)) {
		return wordArt(
			renderSvgWarp({
				width,
				height,
				style,
				fontFamily,
				fontSize,
				measure: defaults.measureText,
				segments: prepare(renderedSegments, fontScale),
				openText: openText(undefined, 'middle'),
				span,
				registerPath(d) {
					const id = `warp_${ctx.slideIndex}_${++ctx.textPathCounter}`;
					ctx.defs.push(`<path${attrs({ id, d })}/>`);
					return id;
				},
			}),
		);
	}
	if (ctx && defaults.textPaths && style?.textWarpPreset) {
		const envelope = renderSvgEnvelope({
			width,
			height,
			style,
			fontFamily,
			fontSize,
			measure: defaults.measureText,
			segments: prepare(renderedSegments, fontScale),
			text: (run, x, y, advance) =>
				openText(x, 'start', false, y) + span(run, false, advance) + '</text>',
			define(markup) {
				const id = `warp_${ctx.slideIndex}_${++ctx.textPathCounter}`;
				ctx.defs.push(markup(id));
				return id;
			},
		});
		if (envelope) return wordArt(envelope);
	}
	if (defaults.physicalTextSize) {
		const lines = physicalLines(fontScale);
		const geometry = {
			boxHeight: height,
			defaultFontSize: fontSize,
			defaultFontFamily: fontFamily,
			bodyStyle: style,
			lineSpacingReduction,
			columns,
			pitch: vertical?.pitch,
		};
		if (onHeight && !sideways) {
			const total = svgTextHeight(lines, geometry);
			onHeight(
				total + (style?.bodyInsetTop ?? 0) + (style?.bodyInsetBottom ?? 0),
				total / lines.length,
			);
		}
		const places = (vertical?.place ?? placeSvgTextLines)(lines, geometry);
		const measureRun = (run: TextSegment) =>
			measureSvgTextRun(run.text, run, fontSize, fontFamily, measure);
		const drawPlainRuns = (
			runs: readonly TextSegment[],
			x: number,
			anchor: string,
			baseline: number,
			rtl: boolean,
		) => {
			let shift = 0;
			const spans = runs.map((run) => {
				const next = (run as SvgTextSegment).baselineShift ?? 0;
				const markup = span(run, false, undefined, next - shift);
				shift = next;
				return markup;
			});
			return openText(x, anchor, rtl, baseline) + spans.join('') + '</text>';
		};
		const drawRuns: typeof drawPlainRuns = (runs, x, anchor, baseline, rtl) => {
			const draw = (shown: readonly TextSegment[]) =>
				drawPlainRuns(shown, x, anchor, baseline, rtl);
			if (!host) return draw(runs);
			const line = {
				box: { width, height },
				baseline,
				size: runs.reduce((most, run) => Math.max(most, run.style.fontSize ?? fontSize), 0),
				width: runs.reduce((sum, run) => sum + measureRun(run), Math.abs(x)),
			};
			return effects.text(runs, draw, line, host);
		};
		const drawLine = (line: SvgPhysicalTextLine, baseline: number) => {
			const { runs } = line;
			const placed = { ...line, baseline, fontSize, color };
			if (vertical)
				return vertical.draw(placed, {
					fontFamily,
					measure: measureRun,
					drawRuns,
					placed: defaults.placedLine,
					linkColor,
				});
			return defaults.placedLine &&
				runs.some((run) => run.style.highlightColor || (run as SvgTextSegment).drawing)
				? defaults.placedLine(placed, measureRun, drawRuns)
				: drawRuns(runs, line.x, line.anchor, baseline, line.rtl);
		};
		return orient(
			lines
				.map((line, index) => {
					const { baseline, column } = at(places, index);
					const shift = (style?.rtlColumns ? columns - 1 - column : column) * (columnWidth + gap);
					const { bullet } = line;
					const side = line.rtl ? 'end' : 'start';
					const marker = !bullet
						? ''
						: vertical || (bullet.run as SvgTextSegment).drawing
							? drawLine(
									{ ...line, runs: [bullet.run], x: bullet.x + shift, anchor: side },
									baseline,
								)
							: drawRuns([bullet.run], bullet.x + shift, side, baseline, line.rtl);
					const markup =
						marker + (line.runs.length ? drawLine({ ...line, x: line.x + shift }, baseline) : '');
					host?.budget.spend(markup);
					return markup;
				})
				.join(''),
		);
	}
	const lines = svgTextLines(
		prepare(renderedSegments, fontScale),
		style?.textWrap === 'none' ? Number.POSITIVE_INFINITY : Math.max(1, width - left - right),
		fontSize,
		fontFamily,
		defaults.measureText,
		{ breakWords },
	);
	if (lines.every((line) => !line.length)) return '';
	return orient(
		openText(textX, textAnchor, style?.rtl) +
			lines.flatMap((line) => line.map((run, index) => span(run, index === 0))).join('') +
			'</text>',
	);
}

function hasPaintedFill(style: ShapeStyle): boolean {
	return (
		style.fillOpacity !== 0 &&
		style.fillMode !== 'none' &&
		(style.fillMode === 'gradient' ||
			style.fillMode === 'pattern' ||
			style.fillMode === 'image' ||
			(style.fillColor !== undefined && style.fillColor !== '' && style.fillColor !== 'none'))
	);
}

function hasPaintedStroke(style: ShapeStyle): boolean {
	return Boolean(
		style.strokeColor &&
		style.strokeColor !== 'none' &&
		style.strokeWidth !== 0 &&
		style.strokeOpacity !== 0,
	);
}

/**
 * An object's paint with its effects. A shape that paints nothing itself gives them to its text
 * (`text`, already drawn); otherwise the text is drawn over them.
 */
function renderShapeEffects(
	body: string,
	text: string,
	el: PptxElementWithShapeStyle,
	ctx: RenderContext,
	defaults: ReturnType<typeof resolveDefaults>,
): string {
	const { objects } = defaults;
	const style = el.shapeStyle;
	if (objects && style) {
		const host = effectHost(ctx, defaults);
		const isPicture = el.type === 'image' || el.type === 'picture';
		const filled = isPicture || hasPaintedFill(style);
		if (!filled && !hasPaintedStroke(style) && el.type !== 'connector')
			return text ? objects.textShape(body + text, el, host) : body;
		const drawn = objects.shape(body, text, el, filled, host);
		if (drawn !== undefined) return drawn;
	}
	return renderShapeShadow(body, el, ctx, defaults) + text;
}

function renderShapeShadow(
	body: string,
	el: PptxElementWithShapeStyle,
	ctx: RenderContext,
	{
		onUnpainted,
		forBrowser,
	}: Pick<ReturnType<typeof resolveDefaults>, 'forBrowser' | 'onUnpainted'>,
): string {
	const style = el.shapeStyle;
	if (!style?.shadowColor || !body || style.shadowOpacity === 0) return body;
	const isPicture = el.type === 'image' || el.type === 'picture';
	if (!hasPaintedFill(style) && !hasPaintedStroke(style) && !isPicture) return body;
	if (
		(style.shadowScaleX ?? 100000) !== 100000 ||
		(style.shadowScaleY ?? 100000) !== 100000 ||
		style.shadowSkewX ||
		style.shadowSkewY
	) {
		onUnpainted?.('Scaled and skewed shadows are not drawn.', 'approximated');
		return `<g data-unpainted-shadow="">${body}</g>`;
	}
	// A filter's region is a share of the object's box, and a browser hides an object without one.
	if (forBrowser && !(el.width > 0 && el.height > 0)) {
		onUnpainted?.('Shadows of lines are not drawn.', 'approximated');
		return body;
	}
	const { dx, dy } = svgShadowOffset(
		el,
		style.shadowOffsetX ?? 0,
		style.shadowOffsetY ?? 0,
		style.shadowRotateWithShape,
	);
	const id = registerFilter(ctx, el);
	const shadow = svgDropShadowElement(
		{
			color: style.shadowColor,
			opacity: style.shadowOpacity ?? 1,
			blur: style.shadowBlur ?? 0,
			dx,
			dy,
		},
		{ number: String, color: (value) => escXml(value) },
	);
	ctx.defs.push(
		`<filter id="${id}" x="-100%" y="-100%" width="300%" height="300%">${withSafeSvgValues(shadow)}</filter>`,
	);
	return `<g filter="url(#${id})">${body}</g>`;
}

/** A compound line in its strands, or `undefined` for a plain line or one that stays whole. */
function renderCompoundLine(
	el: PptxElementWithShapeStyle,
	stroke: Record<string, string | number | undefined>,
	path: 'closed' | 'open' | 'straight',
	draw: (paint: Record<string, string | number | undefined>, ends?: boolean) => string,
	ctx: RenderContext,
	defaults: ReturnType<typeof resolveDefaults>,
): string | undefined {
	const { effects } = defaults;
	const compound = el.shapeStyle?.compoundLine;
	const width = Number(stroke['stroke-width'] ?? 0);
	if (!effects || !compound || compound === 'sng' || !(width > 0) || stroke.stroke === 'none')
		return undefined;
	const { define } = effectHost(ctx, defaults);
	const lines = effects.compoundLine({ compound, width, box: el, path, draw, stroke, define });
	if (lines === undefined)
		defaults.onUnpainted?.('Some compound lines are drawn as one line.', 'approximated');
	return lines;
}

function renderShapeBody(
	el: PptxElement,
	ctx: RenderContext,
	defaults: ReturnType<typeof resolveDefaults>,
): string {
	const { onUnpainted } = defaults;
	if (el.type !== 'shape' && el.type !== 'text') {
		return '';
	}

	const shapeStyle = 'shapeStyle' in el ? el.shapeStyle : undefined;
	const fillColor = shapeStyle?.fillColor ?? 'none';
	const strokeColor = shapeStyle?.strokeColor ?? 'none';
	const strokeWidth = shapeStyle?.strokeWidth ?? (strokeColor !== 'none' ? 1 : 0);
	const fillMode = shapeStyle?.fillMode;

	// Determine fill value
	let fill = fillColor;
	if (fillMode === 'none') {
		fill = 'none';
	} else if (fillMode === 'pattern' && shapeStyle?.fillPatternPreset) {
		fill =
			registerPattern(
				ctx,
				shapeStyle.fillPatternPreset,
				shapeStyle.fillColor,
				shapeStyle.fillPatternBackgroundColor,
			) ?? fillColor;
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
	const { 'stroke-opacity': strokeOpacity, ...lineAttrs } = strokeAttributes(
		shapeStyle,
		strokeColor,
		strokeWidth,
		defaults,
		ctx,
	);
	/** Line ends belong to open paths only. */
	let open = false;
	const endsOf = (d: string) => {
		if (/z\s*$/iu.test(d)) return {};
		open = true;
		return lineEndAttributes(ctx, shapeStyle, { color: strokeColor, width: strokeWidth });
	};

	let picture = '';
	if (shapeStyle?.fillMode === 'image') {
		const filled = svgPictureFill({
			width: el.width,
			height: el.height,
			style: shapeStyle,
			outline: outlinePath(el) || `M0 0H${el.width}V${el.height}H0Z`,
			id: `picture-fill-${ctx.slideIndex}-${ctx.pictureClipCounter++}`,
			define: (markup) => ctx.defs.push(markup),
			tileSize: defaults.tileSize,
		});
		if (filled) {
			picture = filled;
			fill = 'none';
		} else onUnpainted?.('A picture fill was left out.');
	}

	const commonAttrs: Record<string, string | number | undefined> = {
		fill,
		...lineAttrs,
		'fill-opacity': fillOpacity,
		'stroke-opacity': strokeOpacity,
	};
	const whole = renderShapeOutline(el, commonAttrs, endsOf);
	const compound = renderCompoundLine(
		el,
		{ ...lineAttrs, 'stroke-opacity': strokeOpacity },
		open ? 'open' : 'closed',
		(paint, ends) => renderShapeOutline(el, paint, ends ? endsOf : () => ({})),
		ctx,
		defaults,
	);
	return (
		picture +
		(compound === undefined
			? whole
			: renderShapeOutline(el, { fill, 'fill-opacity': fillOpacity }, () => ({})) + compound)
	);
}

/** The shape's own geometry, painted with `commonAttrs`. */
function renderShapeOutline(
	el: Extract<PptxElement, { type: 'shape' | 'text' }>,
	commonAttrs: Record<string, string | number | undefined>,
	endsOf: (d: string) => Record<string, string | undefined>,
): string {
	const shapeType = el.shapeType;
	const { fill, stroke: strokeColor } = commonAttrs;

	if ('customGeometryPaths' in el && el.customGeometryPaths?.length) {
		return customGeometryPathsInPixels(el.customGeometryPaths, el.width, el.height)
			.map(
				({ d, fillMode, stroke }) =>
					`<path${attrs({
						...commonAttrs,
						fill: fillMode === 'none' ? 'none' : fill,
						stroke: stroke === false ? 'none' : strokeColor,
						'fill-rule': 'evenodd',
						...endsOf(d),
						d,
					})} />`,
			)
			.join('');
	}
	if (el.type === 'shape' && el.pathData) {
		return `<path${attrs({
			...commonAttrs,
			...endsOf(el.pathData),
			d: el.pathData,
			'fill-rule': 'evenodd',
		})} />`;
	}

	if (getShapeType(shapeType) === 'roundRect') {
		return `<rect${attrs({
			...commonAttrs,
			width: el.width,
			height: el.height,
			rx: getRoundRectRadiusPx(el),
		})} />`;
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
								...endsOf(d),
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

/** The element's outline as path data, empty for a plain rectangle. */
function outlinePath(
	el: Extract<PptxElement, { type: 'image' | 'picture' | 'shape' | 'text' }>,
): string {
	if ('customGeometryPaths' in el && el.customGeometryPaths?.length) {
		return customGeometryPathsInPixels(el.customGeometryPaths, el.width, el.height)
			.filter((path) => path.fillMode !== 'none')
			.map((path) => path.d)
			.join(' ');
	}
	const authored = el.shapeType?.trim();
	const preset =
		authored && !/^rect$/i.test(authored)
			? authored
			: 'cropShape' in el
				? presetGeometryForCropShape(el.cropShape)
				: undefined;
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
	defaults: ReturnType<typeof resolveDefaults>,
): string {
	const { onPlaceholder, forBrowser, tileSize } = defaults;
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

	const image = (width: number, height: number, more = '') =>
		`<image${attrs({
			width,
			height,
			preserveAspectRatio: 'none',
			opacity: opacity !== undefined && opacity < 1 ? opacity : undefined,
		})} href="${escXml(imageData)}"${more} />`;
	const clip = outlinePath(el);
	const id = `picture-clip-${ctx.slideIndex}-${ctx.pictureClipCounter++}`;
	const tiled = isTiledPicture(el);
	const tile =
		tiled &&
		(forBrowser || tileSize) &&
		svgBackgroundTilePattern(`${id}_tile`, el, imageData, (w, h) => image(w, h), tileSize);
	if (tile) ctx.defs.push(tile);
	else if (tiled) defaults.onUnpainted?.('A tiled picture is stretched.', 'approximated');
	const cropped = tile
		? `<rect${attrs({ width: el.width, height: el.height, fill: `url(#${id}_tile)` })}${filterAttr} />`
		: wrapSvgImageCrop(el, () => image(el.width, el.height, filterAttr));
	const style = el.shapeStyle;
	const paint = (attributes: Record<string, string | number | undefined>) =>
		clip
			? `<path${attrs({ ...attributes, d: clip })} />`
			: `<rect${attrs({ ...attributes, width: el.width, height: el.height })} />`;
	const backing =
		style?.fillColor && style.fillColor !== 'none' && style.fillMode === 'solid'
			? paint({ fill: style.fillColor, 'fill-opacity': style.fillOpacity })
			: '';
	const strokeColor = style?.strokeColor;
	const strokeWidth = style?.strokeWidth ?? 1;
	const stroke =
		strokeColor && strokeColor !== 'none' && strokeWidth > 0
			? strokeAttributes(style, strokeColor, strokeWidth, defaults, ctx)
			: undefined;
	const border = stroke
		? (renderCompoundLine(el, stroke, 'closed', paint, ctx, defaults) ??
			paint({ fill: 'none', ...stroke }))
		: '';
	if (!clip) return backing + cropped + border;
	ctx.defs.push(`<clipPath id="${id}"><path d="${escXml(clip)}" /></clipPath>`);
	return `${backing}<g clip-path="url(#${id})">${cropped}</g>${border}`;
}

function registerFilter(ctx: RenderContext, el: PptxElement): string {
	// Stable id derived from the slide-local element index so filters dedupe
	// across re-renders without colliding across slides.
	const i = ctx.filterCounter++;
	void el;
	return `${ctx.slideIndex}-${i}`;
}

function renderConnector(
	el: PptxElement,
	ctx: RenderContext,
	defaults: ReturnType<typeof resolveDefaults>,
): string {
	if (el.type !== 'connector') {
		return '';
	}

	const shapeStyle = el.shapeStyle;
	const strokeColor = shapeStyle?.strokeColor ?? '#000000';
	const strokeWidth = shapeStyle?.strokeWidth ?? 1;
	const stroke = strokeAttributes(shapeStyle, strokeColor, strokeWidth, defaults, ctx);
	const ends = lineEndAttributes(ctx, shapeStyle, { color: strokeColor, width: strokeWidth });

	const shapeType = el.shapeType;
	const paths =
		shapeType && shapeType !== 'line' && shapeType !== 'straightConnector1'
			? evaluatePresetShape(shapeType, el.width, el.height, el.shapeAdjustments)?.paths
			: undefined;
	const bent = paths?.length ? paths : undefined;
	const draw = (paint: Record<string, string | number | undefined>, withEnds = false) => {
		const line = withEnds ? { ...paint, ...ends } : paint;
		return bent
			? bent.map(({ d }) => `<path${attrs({ fill: 'none', ...line, d })} />`).join('')
			: `<line${attrs({ x1: 0, y1: 0, x2: el.width, y2: el.height, ...line })} />`;
	};
	return (
		renderCompoundLine(el, stroke, bent ? 'open' : 'straight', draw, ctx, defaults) ??
		draw(stroke, true)
	);
}

/** What a cell or a whole table is filled with, as a `fill` value and its opacity. */
function cellFill(style: PptxTableCellStyle | undefined, ctx: RenderContext): string {
	if (style?.fillMode === 'gradient' && style.gradientFillStops?.length)
		return (
			registerGradient(ctx, {
				type: style.gradientFillType,
				angle: style.gradientFillAngle,
				stops: style.gradientFillStops,
			}) ?? 'none'
		);
	if (style?.fillMode === 'pattern' && style.patternFillPreset) {
		const { patternFillPreset, patternFillForeground, patternFillBackground } = style;
		const pattern = registerPattern(
			ctx,
			patternFillPreset,
			patternFillForeground &&
				cellColorWithAlpha(patternFillForeground, style.patternFillForegroundAlpha),
			patternFillBackground &&
				cellColorWithAlpha(patternFillBackground, style.patternFillBackgroundAlpha),
		);
		if (pattern) return pattern;
	}
	if (style?.fillMode === 'none' || !style?.backgroundColor) return 'none';
	return cellColorWithAlpha(style.backgroundColor, style.backgroundAlpha);
}

/** The layer under every cell (`tableFill`, already resolved to explicit colours). */
function tableBackdrop(fill: ParsedTableStyleFill | undefined, ctx: RenderContext): string {
	if (!fill || fill.noFill) return 'none';
	const { gradient, pattern } = fill;
	if (gradient)
		return cellFill(
			{
				fillMode: 'gradient',
				gradientFillType: gradient.type,
				gradientFillAngle: gradient.angle,
				gradientFillStops: gradient.stops.map(({ position, fill: { color, alpha } }) => ({
					// Percentages here; the gradient reader takes one or less for a share.
					position: position / 100,
					color: color ?? '#000000',
					opacity: alpha === undefined ? undefined : alpha / 100_000,
				})),
			},
			ctx,
		);
	if (pattern)
		return cellFill(
			{
				fillMode: 'pattern',
				patternFillPreset: pattern.preset,
				patternFillForeground: pattern.foreground?.color,
				patternFillBackground: pattern.background?.color,
			},
			ctx,
		);
	return fill.color ?? 'none';
}

function renderTable(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	if (el.type !== 'table') {
		return '';
	}

	const tableData = el.tableData;
	if (!tableData || !tableData.rows.length) {
		return `<rect${attrs({ width: el.width, height: el.height, fill: '#F0F0F0', stroke: '#CCC', 'stroke-width': 1 })} />`;
	}

	const { rows, columnWidths } = tableData;
	const cellCount = rows.reduce((sum, row) => sum + row.cells.length, 0);
	const budget = new MarkupBudget(ctx);
	budget.reserve(cellCount);
	const columnCount = rows.reduce(
		(most, row) => Math.max(most, row.cells.length),
		columnWidths.length,
	);
	/** Columns are counted from the left; a right-to-left table has its first one at the right. */
	const fromLeft = (column: number, count = 1) =>
		tableData.rtl ? columnCount - column - count : column;
	const columns = [0];
	const columnWidth = (column: number) => {
		const share = columnWidths[fromLeft(column)] ?? 1 / columnCount;
		return (Number.isFinite(share) ? share : 0) * el.width;
	};
	for (let ci = 0; ci < columnCount; ci++) columns.push(at(columns, ci) + columnWidth(ci));
	const heights = rows.map(({ height }) =>
		height !== undefined && Number.isFinite(height) ? height : el.height / rows.length,
	);

	const cells = svgTableCells(rows, columnCount).map(({ cell, span }) => {
		span.column = fromLeft(span.column, span.columns);
		let width = 0;
		for (let unit = 0; unit < span.columns; unit++) width += columnWidth(span.column + unit);
		return { cell, span, width };
	});
	const spanHeight = ({ row, rows: count }: CellSpan) =>
		heights.slice(row, row + count).reduce((sum, height) => sum + height, 0);

	// A row is at least as high as its text, as it is on screen; a file can hold a lower height.
	const texts = new Map<object, { markup: string; height: number }>();
	if (defaults.physicalTextSize) {
		const lastRow = ({ row, rows: count }: CellSpan) => row + count - 1;
		for (const { cell, span, width } of [...cells].sort((a, b) => a.span.rows - b.span.rows)) {
			if (!cell.text && !cell.textSegments?.length) continue;
			const height = spanHeight(span);
			let needed = 0;
			let line = 0;
			let guessed = false;
			const fontSize = cellFontSize(cell.style, tableData.defaultCellFontSize, defaults);
			const markup = renderCellText(
				el,
				cell,
				fontSize,
				{ width, height },
				{
					...defaults,
					measureText(text, font) {
						const advance = defaults.measureText?.(text, font) ?? NaN;
						guessed ||= !(defaults.knowsTextWidth?.(text, font) ?? Number.isFinite(advance));
						return advance;
					},
				},
				ctx,
				(total, average) => {
					needed = total;
					line = average;
				},
			);
			texts.set(cell, { markup, height });
			budget.spend(markup);
			// Less than half a line is a difference between font measurements, not another line. With
			// guessed widths a whole line can be: the text may have wrapped once too often.
			if (needed - height > line * (guessed ? 1.4 : 0.4))
				heights[lastRow(span)]! += needed - height;
		}
	}
	const tops = [0];
	for (const height of heights) tops.push(at(tops, tops.length - 1) + height);

	const parts: string[] = [];
	/** Effects belong to the fills and borders; the text then lies on top of them all. */
	const lifted = defaults.objects?.has(el) ? [] : parts;
	const add = (markup: string, charged = false) => {
		if (!charged) budget.spend(markup);
		(charged ? lifted : parts).push(markup);
	};
	const backdrop = tableBackdrop(tableData.tableFill, ctx);
	if (backdrop !== 'none')
		add(`<rect${attrs({ width: el.width, height: at(tops, rows.length), fill: backdrop })} />`);
	const backdropPicture = tableData.tableFill?.image?.data;
	if (backdropPicture) {
		const size = { width: el.width, height: at(tops, rows.length) };
		const picture = svgPictureFill({
			...size,
			style: { fillMode: 'image', fillImageUrl: backdropPicture },
			outline: `M0 0H${size.width}V${size.height}H0Z`,
			id: `picture-fill-${ctx.slideIndex}-${ctx.pictureClipCounter++}`,
			define: (markup) => ctx.defs.push(markup),
			tileSize: defaults.tileSize,
		});
		if (picture) add(picture);
		else defaults.onUnpainted?.('A picture fill was left out.');
	}
	/** Drawn after every fill, so that a neighbour's fill does not cover half a line. */
	const edges = new SvgTableEdges();
	const diagonals: string[] = [];

	for (const { cell, span, width } of cells) {
		const box = {
			x: at(columns, span.column),
			y: at(tops, span.row),
			width,
			height: spanHeight(span),
		};
		const place = (markup: string, charged?: boolean) =>
			add(`<g${attrs({ transform: `translate(${box.x} ${box.y})` })}>${markup}</g>`, charged);
		const fill = cellFill(cell.style, ctx);
		// Without the deck's table styles a thin grid shows where the cells are.
		const grid = !defaults.physicalTextSize && !hasSvgCellBorders(cell.style);
		if (fill !== 'none' || grid)
			add(
				`<rect${attrs({
					...box,
					fill,
					stroke: grid ? (cell.style?.borderColor ?? '#CCCCCC') : 'none',
					'stroke-width': grid ? 0.5 : undefined,
				})} />`,
			);
		if (cell.style?.fillMode === 'image') {
			const picture = svgPictureFill({
				width: box.width,
				height: box.height,
				style: {
					fillMode: 'image',
					fillImageUrl: cell.style.backgroundImageFillData,
					fillOpacity: cell.style.backgroundImageFillOpacity,
					...(cell.style.backgroundImageFillTile && {
						fillImageMode: 'tile',
						fillImageLayout: cell.style.backgroundImageFillTile,
					}),
				},
				outline: `M0 0H${box.width}V${box.height}H0Z`,
				id: `picture-fill-${ctx.slideIndex}-${ctx.pictureClipCounter++}`,
				define: (markup) => ctx.defs.push(markup),
				tileSize: defaults.tileSize,
			});
			if (picture) place(picture);
			else defaults.onUnpainted?.('A picture fill was left out.');
		}
		if (cell.style && !grid) {
			edges.add(span, cell.style);
			diagonals.push(svgCellDiagonals(box, cell.style));
		}
		const text = texts.get(cell);
		if (text)
			place(
				text.height === box.height
					? text.markup
					: renderCellText(
							el,
							cell,
							cellFontSize(cell.style, tableData.defaultCellFontSize, defaults),
							box,
							defaults,
							ctx,
						),
				true,
			);
		else if (cell.text && !defaults.physicalTextSize)
			add(
				`<text${attrs(
					{
						x: box.x + 4,
						y: box.y + box.height / 2,
						'dominant-baseline': 'central',
						'font-family': defaults.defaultFontFamily,
						'font-size': cellFontSize(cell.style, undefined, defaults),
						fill: cell.style?.color ?? '#000000',
						'font-weight': cell.style?.bold ? 'bold' : undefined,
					},
					true,
				)}>${escXml(cell.text)}</text>`,
			);
	}
	const table = parts.join('') + edges.markup(columns, tops, strokeDashArray) + diagonals.join('');
	return lifted === parts
		? table
		: defaults.objects!.table(
				table,
				lifted.join(''),
				el,
				at(tops, rows.length),
				effectHost(ctx, defaults),
			);
}

/** Table-cell sizes are stored in points, while the SVG viewBox uses CSS pixels. */
function cellFontSize(
	style: PptxTableCellStyle | undefined,
	inherited: number | undefined,
	defaults: ReturnType<typeof resolveDefaults>,
): number {
	const points = style?.fontSize ?? (defaults.physicalTextSize ? inherited : undefined);
	return points === undefined ? defaults.defaultFontSize : points * (96 / 72);
}

const CELL_TEXT_EFFECTS = [
	'textShadowColor',
	'textShadowBlur',
	'textShadowOffsetX',
	'textShadowOffsetY',
	'textShadowOpacity',
	'textGlowColor',
	'textGlowRadius',
	'textGlowOpacity',
] as const;

const cellTextEffects = (style: PptxTableCellStyle): Partial<TextStyle> =>
	Object.fromEntries(
		CELL_TEXT_EFFECTS.flatMap((key) => (style[key] === undefined ? [] : [[key, style[key]]])),
	);

function renderCellText(
	table: PptxElement,
	cell: PptxTableCell,
	fontSize: number,
	box: { width: number; height: number },
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
	onHeight?: (height: number, line: number) => void,
): string {
	const own = cell.style;
	// Loaded runs can override a table region's font, including explicit regular weight
	// in a bold header. Use the same runs to measure row growth and to draw the cell.
	const loaded =
		!cell.textSegments?.length && cell.textRuns?.length ? tableCellRunSegments(cell) : undefined;
	const segments =
		loaded && tableCellSegmentsText(loaded) === cell.text ? loaded : cell.textSegments;
	const style: TextStyle = {
		fontSize,
		fontFamily: own?.fontFamily ?? defaults.defaultFontFamily,
		color: own?.color ?? '#000000',
		bold: own?.bold,
		italic: own?.italic,
		...(own?.textDirection && {
			textDirection:
				own.textDirection === 'vert'
					? 'vertical'
					: own.textDirection === 'vert270'
						? 'vertical270'
						: own.textDirection,
		}),
		align: own?.align,
		...(own?.vAlign && { vAlign: own.vAlign }),
		// Authored segments have their own effects. Loaded runs keep these on the cell.
		...(own && !cell.textSegments?.length && cellTextEffects(own)),
		bodyInsetLeft: own?.marginLeft ?? 9.6,
		bodyInsetRight: own?.marginRight ?? 9.6,
		bodyInsetTop: own?.marginTop ?? 4.8,
		bodyInsetBottom: own?.marginBottom ?? 4.8,
	};
	return renderText(
		{
			type: 'text',
			id: table.id,
			x: 0,
			y: 0,
			width: box.width,
			height: box.height,
			text: cell.text,
			textStyle: style,
			textSegments: segments?.map((segment) => ({
				...segment,
				style: { ...style, ...segment.style },
			})),
		},
		defaults,
		ctx,
		onHeight,
	);
}

function renderGroup(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	if (el.type !== 'group') {
		return '';
	}

	if (ctx.groupDepth >= MAX_ELEMENT_DEPTH) {
		defaults.onUnpainted?.(TOO_DEEP);
		return '';
	}
	const parts: string[] = [];
	const mirrored = ctx.mirrored;
	ctx.groupDepth++;
	ctx.mirrored = mirrored !== mirrorsContent(el);
	try {
		for (const child of el.children) {
			parts.push(renderElement(child, defaults, ctx));
		}
	} finally {
		ctx.mirrored = mirrored;
		ctx.groupDepth--;
	}
	const plain = parts.join('');
	const { objects } = defaults;
	if (!objects?.has(el)) return plain;
	const firstDef = ctx.defs.length;
	try {
		const drawn = objects.group(parts, el, effectHost(ctx, defaults));
		admitMarkup(ctx, '', firstDef);
		return drawn;
	} catch (error) {
		// The children are drawn and charged; they are not lost for the group's own effects.
		if (!(error instanceof MarkupLimitError)) throw error;
		ctx.defs.length = firstDef;
		defaults.onUnpainted?.('The effects of a group were left out.', 'approximated');
		return plain;
	}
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

/** Objects nested deeper than the file reader follows. */
export const TOO_DEEP = 'Objects nested too deep in groups were left out.';
const TOO_LARGE = 'An object was left out: the slide is too large to draw in full.';

/** Objects reached after the time the caller allows. */
export const TOO_SLOW = 'Objects were left out: the export reached its time limit.';

/** Refuses an object that is bound to be too large, by what is known before it is drawn. */
function reserveMarkup(el: PptxElement, ctx: RenderContext): void {
	const budget = new MarkupBudget(ctx);
	switch (el.type) {
		case 'smartArt':
			return budget.reserve(el.smartArtData?.drawingShapes?.length ?? 1);
		case 'ink':
			return budget.reserve(el.inkPaths.length);
		case 'contentPart':
			return budget.reserve(el.inkStrokes?.length ?? 1);
		case 'image':
		case 'picture':
			return budget.reserve(1, el.imageData?.length);
		case 'text':
		case 'shape':
			// Text and pictures are written out in full.
			return budget.reserve(
				1,
				(el.text?.length ?? 0) +
					(el.shapeStyle?.fillMode === 'image' ? (el.shapeStyle.fillImageUrl?.length ?? 0) : 0),
			);
		default:
			return budget.reserve(1);
	}
}

/** One object; with a listener for what is missing, a broken one does not cost the whole slide. */
function renderElement(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	const { onUnpainted, outOfTime } = defaults;
	if (outOfTime?.()) {
		if (!el.hidden) onUnpainted?.(TOO_SLOW);
		return '';
	}
	const firstDef = ctx.defs.length;
	try {
		if (el.type !== 'group' && !el.hidden) reserveMarkup(el, ctx);
		return paintElement(el, defaults, ctx);
	} catch (error) {
		const limit = error instanceof MarkupLimitError ? error : undefined;
		if (!onUnpainted && !limit) throw error;
		ctx.defs.length = firstDef;
		// Its arrow heads are gone with the definitions.
		ctx.markerCache.clear();
		ctx.textPictures.stretch.clear();
		ctx.textPictures.tile.clear();
		ctx.wasted.elements += limit?.drawn.elements ?? 0;
		ctx.wasted.characters += limit?.drawn.characters ?? 0;
		onUnpainted?.(
			limit
				? TOO_LARGE
				: outOfTime?.()
					? TOO_SLOW
					: 'An object could not be drawn and was left out.',
		);
		return '';
	}
}

function paintElement(
	el: PptxElement,
	defaults: ReturnType<typeof resolveDefaults>,
	ctx: RenderContext,
): string {
	if (el.hidden) {
		return '';
	}
	if (
		!Number.isFinite(el.x) ||
		!Number.isFinite(el.y) ||
		!Number.isFinite(el.width) ||
		!Number.isFinite(el.height) ||
		(el.rotation !== undefined && !Number.isFinite(el.rotation))
	) {
		defaults.onPlaceholder?.(el.type);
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
	defaults.onElement?.(el);
	const transform = renderTransform(el);
	const opacity = el.opacity;
	const firstDef = ctx.defs.length;
	let inner: string | null = '';

	switch (el.type) {
		case 'text':
		case 'shape':
			inner = renderShapeEffects(
				renderShapeBody(el, ctx, defaults),
				renderShapeText(el, defaults, ctx),
				el,
				ctx,
				defaults,
			);
			break;

		case 'connector':
			inner = renderConnector(el, ctx, defaults);
			if (defaults.objects) inner = renderShapeEffects(inner, '', el, ctx, defaults);
			break;

		case 'image':
		case 'picture':
			inner = renderShapeEffects(renderImageElement(el, ctx, defaults), '', el, ctx, defaults);
			break;

		case 'table':
			inner = renderTable(el, defaults, ctx);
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
					paintShape: (body, shape) =>
						defaults.objects?.smartArtShape(body, shape, effectHost(ctx, defaults)) ?? body,
				},
			);
			// A browser without the font takes a similar one, not its own default serif.
			if (inner && defaults.forBrowser)
				inner = inner.replace(
					/font-family="([^",&]+)"/gu,
					(_, family: string) => `font-family="${escXml(cssFontFamily(family))}"`,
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

	if (el.type === 'smartArt' && inner?.includes('data-flat-smartart='))
		defaults.onUnpainted?.('3-D formatting is drawn flat.', 'approximated');
	// These painters write their attributes themselves.
	if (inner && (el.type === 'chart' || el.type === 'smartArt' || el.type === 'contentPart'))
		inner = withSafeSvgValues(inner);
	if (inner && defaults.objects?.has(el)) {
		const host = effectHost(ctx, defaults);
		if (el.type === 'chart') inner = defaults.objects.chart(inner, el, host);
		if (el.type === 'smartArt') inner = defaults.objects.smartArt(inner, el, host);
	}
	if (inner === null) {
		defaults.onPlaceholder?.(el.type);
		inner = renderPlaceholder(el);
	}
	if (!inner) {
		return '';
	}
	// A group's children were charged one by one.
	if (el.type !== 'group') admitMarkup(ctx, inner, firstDef);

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
	tilePictures: boolean,
): string {
	const backgroundImage = slide.backgroundImage;
	if (backgroundImage) {
		const properties = slide.backgroundImageProperties;
		const render = (width: number, height: number, stretch: boolean) =>
			`<image${attrs({
				width,
				height,
				opacity: splitImageEffectsOpacity(properties?.imageEffects).opacity,
				preserveAspectRatio: stretch ? 'none' : 'xMidYMid slice',
			})} href="${escXml(backgroundImage)}" />`;
		const frame = { ...properties, width, height };
		const id = `background_tile_${ctx.slideIndex}`;
		const pattern = tilePictures && svgBackgroundTilePattern(id, frame, backgroundImage, render);
		if (pattern) {
			ctx.defs.push(pattern);
			return `<rect${attrs({ width, height, fill: '#FFFFFF' })} /><rect${attrs({ width, height, fill: `url(#${id})` })} />`;
		}
		const image = wrapSvgBackgroundImage(frame, render);
		return `<rect${attrs({ width, height, fill: '#FFFFFF' })} />${image}`;
	}

	if (slide.backgroundPattern) {
		const { preset, fgColor, bgColor } = slide.backgroundPattern;
		const fill = registerPattern(ctx, preset, fgColor, bgColor);
		if (fill) return `<rect${attrs({ width, height, fill })} />`;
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

/** The background, or a plain one when its picture alone is more than the slide may hold. */
function chargedBackground(
	slide: PptxSlide,
	width: number,
	height: number,
	ctx: RenderContext,
	tilePictures: boolean,
	onUnpainted: SvgExportOptions['onUnpainted'],
): string {
	const firstDef = ctx.defs.length;
	try {
		new MarkupBudget(ctx).reserve(1, slide.backgroundImage?.length ?? 0);
		const markup = renderBackground(slide, width, height, ctx, tilePictures);
		admitMarkup(ctx, markup, firstDef);
		return markup;
	} catch (error) {
		if (!(error instanceof MarkupLimitError)) throw error;
		ctx.defs.length = firstDef;
		// A plain colour is drawn all the same.
		if (
			slide.backgroundImage ||
			slide.backgroundPattern ||
			slide.backgroundGradient ||
			slide.backgroundGradientFill?.fillGradientStops?.length
		)
			onUnpainted?.('The slide background was left out: it is too large.');
		return `<rect${attrs({ width, height, fill: slide.backgroundColor ?? '#FFFFFF' })} />`;
	}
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
	 * @throws RangeError when either viewport dimension is not a positive finite number, or when
	 * `idNamespace` holds a character other than an ASCII letter, a digit, `_` or `-`.
	 */
	static exportSlide(
		slide: PptxSlide,
		width: number,
		height: number,
		options?: SvgExportOptions,
	): string {
		if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
			throw new RangeError('Slide SVG viewport dimensions must be positive finite numbers');
		}
		if (/[^\w-]/u.test(String(options?.idNamespace ?? '')))
			throw new RangeError('An SVG id namespace may hold only letters, digits, "_" and "-"');
		const defaults = resolveDefaults(options);
		// Without a namespace from the caller, the element count is a stable slide-local one.
		const ctx = createRenderContext(
			options?.idNamespace ?? finiteNumberText(slide.elements.length),
			options?.limits,
		);

		const bodyParts: string[] = [];
		if (!options?.transparentBackground)
			bodyParts.push(
				chargedBackground(
					slide,
					width,
					height,
					ctx,
					options?.backgroundPictureTiling !== false,
					defaults.onUnpainted,
				),
			);

		for (const el of slide.elements) {
			bodyParts.push(renderElement(el, defaults, ctx));
		}

		options?.onUsed?.({
			elements: ctx.used.elements + ctx.wasted.elements,
			characters: ctx.used.characters + ctx.wasted.characters,
		});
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
