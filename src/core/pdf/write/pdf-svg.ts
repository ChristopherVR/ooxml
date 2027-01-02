/**
 * Convert one static page SVG (from `exportPageSvg`) into a vector PDF page: paths with fill,
 * stroke, dash, caps and joins, arrowhead markers, rect clips, real text and embedded images.
 * What the PDF cannot draw degrades and is listed (`degraded`); what it cannot represent at all
 * throws `PdfFallback` inside `convertSvgPage`, which then reports `fallback` so the caller can
 * use a picture of the page instead.
 */
import type { PdfFontSet } from './pdf-embedded-font';
import type { AffineMatrix } from '../../geometry/affine';
import { PdfVectorPage, type PdfImageResource, type PdfSoftMask } from './pdf-vector';
import { pathOperators, parsePath, type PathSegment } from './pdf-path';
import { mapShading, paintPdfImage, paintPdfPath, type PdfPathPaintOptions } from './pdf-drawing';
import { drawSvgText, type SvgFontFamilyMapper } from './pdf-svg-text';
import {
	coversPlane,
	gradientPaint,
	gradientStops,
	isGradient,
	pathBounds,
	SpreadBudget,
	type GradientPaint,
} from './pdf-svg-gradient';
import type { SvgLetters, SvgRegions } from './pdf-svg-on-demand';
import type { RegionPaint } from './pdf-svg-regions';
import { PDF_SVG_NOTES, type PdfSvgNoteCode } from './pdf-svg-notes';
import { childElements, descendantElements, elementId } from './pdf-svg-dom';
import { lineEnds, placedMarkers } from './pdf-svg-line';
import { basicShapePath } from './pdf-svg-shapes';
import {
	paintBlurredCopy,
	paintShapeEffectChain,
	readFadeMask,
	readShapeEffects,
} from './pdf-svg-effects';
import {
	paintSvgShadow,
	readShadowFilter,
	repeatedId,
	type CollectContext,
} from './pdf-svg-shadow';
import { SvgClips, writeSvgClips } from './pdf-svg-clip';
import { viewBoxMatrix } from './pdf-svg-viewbox';
import {
	inherited,
	hrefOf,
	number,
	parseColor,
	parseTransform,
	PdfFallback,
	resolveCurrentColor,
	urlId,
	type Rgba,
} from './pdf-svg-style';

export interface SvgPageConversion {
	/** The vector page, or `undefined` when `fallback` lists why it cannot be vector. */
	page?: PdfVectorPage;
	fallback: string[];
	degraded: string[];
}

/** Paints what belongs in an empty `<g data-pdf-slot="name"/>`, in that group's coordinates. */
export type SvgSlotPainter = (name: string, page: PdfVectorPage) => void;

const MAX_NODES = 250_000;
const SKIPPED = new Set([
	'defs',
	'title',
	'desc',
	'metadata',
	'clipPath',
	'marker',
	'symbol',
	'linearGradient',
	'radialGradient',
	'stop',
	'filter',
	'mask',
	'style',
]);

/** Every distinct image `href` (data URL) the page draws, for the caller to decode. */
export function collectSvgImages(svg: Element): string[] {
	const found = new Set<string>();
	const ids = new Map<string, Element>();
	for (const node of descendantElements(svg))
		if (node.hasAttribute('id') && !ids.has(elementId(node))) ids.set(elementId(node), node);
	for (const node of descendantElements(svg)) {
		if (node.localName !== 'use' && node.localName !== 'image') continue;
		const image = imageHref(svg, node, (id) => ids.get(id));
		if (image) found.add(image);
	}
	return [...found];
}

function elementById(root: Element, id: string): Element | undefined {
	for (const node of descendantElements(root))
		if (node.hasAttribute('id') && elementId(node) === id) return node;
	return undefined;
}

function imageHref(
	root: Element,
	node: Element,
	byId = (id: string) => elementById(root, id),
): string | undefined {
	const href = hrefOf(node);
	if (!href) return undefined;
	if (!href.startsWith('#')) return href;
	const target = byId(href.slice(1));
	const image =
		target?.localName === 'image'
			? target
			: target && descendantElements(target).find((child) => child.localName === 'image');
	return image ? (hrefOf(image) ?? undefined) : undefined;
}

/**
 * A tile to paint with. For one of a message also the nodes that each use of it counts as, and what
 * was simplified in it.
 */
interface SvgTile {
	tile: PdfVectorPage;
	matrices: AffineMatrix[];
	cost?: number;
	notes?: ReadonlySet<PdfSvgNoteCode>;
}

class Converter {
	degraded = new Set<PdfSvgNoteCode>();
	/** Set while the content of a mask is recorded, which has to be exact. */
	#masking = false;
	/** The tiles of the patterns drawn so far. */
	readonly #tiles = new Map<Element, SvgTile | undefined>();
	constructor(
		readonly root: Element,
		readonly page: PdfVectorPage,
		readonly images: ReadonlyMap<string, PdfImageResource>,
		readonly fonts?: PdfFontSet,
		readonly familyOf?: SvgFontFamilyMapper,
		readonly allowPathClip = true,
		readonly allowPatterns = true,
		readonly pathPaint?: PdfPathPaintOptions,
		readonly regions?: SvgRegions,
		/** Shared with the tiles of this drawing's patterns. */
		readonly clips = new SvgClips(page.clipWork),
		readonly spread = page.spreadWork ?? new SpreadBudget(),
		readonly work = { nodes: 0 },
	) {}
	slot: SvgSlotPainter | undefined;
	letters: SvgLetters | undefined;
	/** Set while a glow group is drawn: the halo width in the group's units. */
	#glow: number | undefined;
	resetLayer(): void {
		this.#glow = undefined;
	}
	#ids: Map<string, Element> | undefined;
	readonly #byId = (id: string | undefined): Element | undefined => {
		if (!id) return undefined;
		if (!this.#ids) {
			this.#ids = new Map();
			for (const node of descendantElements(this.root))
				if (node.hasAttribute('id')) this.#ids.set(elementId(node), node);
		}
		return this.#ids.get(id);
	};
	/** What draws into a pattern tile, which shares the budgets of the drawing. */
	#tile(root: Element, tile: PdfVectorPage, images: ReadonlyMap<string, PdfImageResource>) {
		const { clips, spread, work } = this;
		return new Converter(
			root,
			tile,
			images,
			undefined,
			undefined,
			true,
			false,
			undefined,
			undefined,
			clips,
			spread,
			work,
		);
	}
	/** Counts what the drawing holds, its tiles included. */
	#count(nodes = 1): void {
		if ((this.work.nodes += nodes) > MAX_NODES) throw new PdfFallback('too many drawing nodes');
	}
	/** The tile of a pattern, recorded once however many shapes it fills. */
	#pattern(value: string | null): SvgTile | undefined {
		const pattern = this.allowPatterns ? this.#byId(urlId(value)) : undefined;
		if (pattern?.localName !== 'pattern') return undefined;
		if (!this.#tiles.has(pattern)) {
			const before = this.work.nodes;
			const recorded = this.#record(pattern);
			// The file holds the tile again for every shape, so what a message draws counts each time.
			const cost =
				recorded && pattern.hasAttribute('data-tile')
					? this.work.nodes - before + Math.ceil(recorded.tile.content.length / 100)
					: 0;
			this.#tiles.set(pattern, recorded && { ...recorded, cost });
		}
		const tile = this.#tiles.get(pattern);
		if (tile?.cost) this.#count(tile.cost);
		for (const note of tile?.notes ?? []) this.degraded.add(note);
		return tile;
	}
	/** Office preset geometry, a single image covering the entire repeating tile, or a tiled picture. */
	#record(pattern: Element): SvgTile | undefined {
		if (!(
			pattern.hasAttribute('data-office-pattern') ||
			pattern.hasAttribute('data-tile') ||
			repeatedId(pattern)
		))
			return undefined;
		const width = number(pattern.getAttribute('width'));
		const height = number(pattern.getAttribute('height'));
		if (!(width > 0 && height > 0)) return undefined;
		const matrices = parseTransform(pattern.getAttribute('patternTransform'));
		if (pattern.getAttribute('data-office-pattern') === 'image') {
			const [child, extra] = childElements(pattern);
			if (!child || extra || !['image', 'use'].includes(child.localName))
				throw new PdfFallback('unsupported Office pattern tile');
			const href = imageHref(this.root, child);
			const image = href && this.images.get(href);
			if (!image) throw new PdfFallback('pattern picture that could not be decoded');
			// Keep the small tile pitch in the matrix so it rounds only after scaling to points.
			const tile = new PdfVectorPage(1, 1);
			paintPdfImage(tile, { image, width: 1, height: 1, alpha: 1, x: 0, y: 0 });
			matrices.push([width, 0, 0, height, 0, 0]);
			return { tile, matrices };
		}
		const tile = new PdfVectorPage(width, height);
		if (!pattern.hasAttribute('data-office-pattern')) {
			// A picture that repeats, with copies of it mirrored in place, or the one group of a tile.
			const converter = this.#tile(this.root, tile, this.images);
			for (const copy of childElements(pattern)) {
				tile.save();
				for (const matrix of parseTransform(copy.getAttribute('transform'))) tile.concat(matrix);
				converter.walk(this.#byId(repeatedId(pattern)) ?? copy, 1);
				tile.restore();
			}
			const [x, y] = ['x', 'y'].map((side) => number(pattern.getAttribute(side)));
			matrices.push([1, 0, 0, 1, x!, y!]);
			return {
				tile,
				matrices,
				...(pattern.hasAttribute('data-tile') && { notes: converter.degraded }),
			};
		}
		const converter = this.#tile(pattern, tile, new Map());
		for (const child of childElements(pattern)) {
			if (!['defs', 'rect', 'circle', 'line', 'polygon', 'path'].includes(child.localName))
				throw new PdfFallback('unsupported Office pattern tile');
			converter.walk(child, 1);
		}
		return { tile, matrices };
	}
	/** A flat colour, or (for fills with `bounds`) a gradient shading. */
	#paint(
		value: string | null,
		bounds?: [number, number, number, number],
		gradient = false,
	): Rgba | GradientPaint | null {
		const id = urlId(value);
		if (!id) return parseColor(value);
		const target = this.#byId(id);
		if (isGradient(target)) {
			if (gradient) {
				const paint = gradientPaint(target, bounds, this.#byId, this.spread);
				if (paint) {
					if (paint.variableOpacity && !paint.shading.opacityMask)
						this.degraded.add('gradientOpacityAveraged');
					if (paint.spreadApproximated) this.degraded.add('gradientSpreadApproximated');
					this.#settle(paint);
					return paint;
				}
			}
			const stops = gradientStops(target, this.#byId);
			const stop = stops[Math.floor(stops.length / 2)];
			this.degraded.add(gradient ? 'gradientFlatFill' : 'gradientOutlineFlat');
			if (!stop) return null;
			const color = parseColor(stop.getAttribute('stop-color') ?? '#000000');
			return color && { ...color, a: color.a * number(stop.getAttribute('stop-opacity'), 1) };
		}
		if ((target as Element | undefined)?.localName === 'pattern')
			throw new PdfFallback('pattern fill');
		return null;
	}
	/** In a mask, notes a gradient that viewers paint in parts or not at all. */
	#settle({ shading, matrices }: GradientPaint): void {
		if (this.#masking && !coversPlane(shading, matrices)) this.degraded.add('gradientFlatFill');
	}
	/** The gradient of an outline, painted along the stroke itself. */
	#strokeGradient(
		value: string | null,
		bounds: [number, number, number, number] | undefined,
		width: number,
	): GradientPaint | undefined {
		const target = this.#byId(urlId(value));
		// A tile has no room for a pattern of its own, and a glow has one colour.
		if (!this.allowPatterns || this.#glow !== undefined || !isGradient(target)) return undefined;
		// Half the width, and as much again for its pointed corners.
		this.spread.margin = width;
		const paint = gradientPaint(target, bounds, this.#byId, this.spread);
		this.spread.margin = 0;
		if (!paint) return undefined;
		if (paint.spreadApproximated) this.degraded.add('gradientSpreadApproximated');
		this.#settle(paint);
		// Differing stop opacities go into the mask the outline is seen through (see `#path`).
		return { ...paint, opacity: paint.variableOpacity ? 1 : (paint.shading.stops[0]!.a ?? 1) };
	}
	/** A fill or outline made of several gradients (`pdf-svg-regions.ts`). */
	#regions(
		value: string | null,
		bounds: [number, number, number, number] | undefined,
	): RegionPaint | undefined {
		const target = this.#byId(urlId(value));
		// As for outlines: a tile has no room for a pattern of its own, and a glow has one colour.
		if (!target || !this.allowPatterns || this.#glow !== undefined) return undefined;
		const paint = this.regions?.regionPaint(target, bounds, this.#byId);
		if (paint?.spreadApproximated) this.degraded.add('gradientSpreadApproximated');
		this.work.nodes += paint?.regions.length ?? 0;
		return paint;
	}
	walk(element: Element, alpha: number): void {
		this.#count();
		const name = element.localName;
		if (SKIPPED.has(name) || element.getAttribute('display') === 'none') return;
		// Only a group can have a part that is seen all the same.
		if (name !== 'g' && element.getAttribute('visibility') === 'hidden') return;
		const shadow = element.hasAttribute('data-shadow');
		const glow = element.hasAttribute('data-glow');
		const fade = this.#fadeMask(element);
		const drawn = fade ? undefined : this.#drawnMask(element);
		if (
			element.hasAttribute('data-reflection')
				? !fade
				: element.hasAttribute('mask') && !fade && !drawn
		) {
			this.degraded.add('reflectionDropped');
			return;
		}
		// Visio's has the lit bevel in it. Others only say here that there is one.
		const bevel = element.getAttribute('data-bevel');
		if (bevel || (bevel === '' && !childElements(element).length)) {
			this.degraded.add('bevelDropped');
			return;
		}
		if (element.hasAttribute('data-solid3d')) this.degraded.add('solid3dFlat');
		if (element.hasAttribute('data-embedded-chart')) throw new PdfFallback('embedded chart');
		const filter = element.hasAttribute('filter');
		const filterNode = filter ? this.#byId(urlId(element.getAttribute('filter'))) : undefined;
		const soft = readShadowFilter(filterNode);
		const effects = soft || !this.allowPatterns ? undefined : readShapeEffects(filterNode);
		const context: CollectContext = {
			fonts: this.fonts,
			familyOf: this.familyOf,
			resolve: this.#byId,
			letters: this.letters,
			opaque: (picture) => {
				const image = this.images.get(imageHref(this.root, picture) ?? '');
				return !!image && !image.alpha;
			},
		};
		let opacity = alpha * number(element.getAttribute('opacity'), 1);
		const transforms = parseTransform(element.getAttribute('transform'));
		const clips = this.clips.steps(element, this.#byId, this.allowPathClip);
		const wrap = transforms.length > 0 || clips.length > 0;
		if (wrap) {
			this.page.save();
			for (const matrix of transforms) this.page.concat(matrix);
			writeSvgClips(this.page, clips);
		}
		// A blurred shadow group is drawn as its soft silhouette; a drop shadow goes beneath.
		let painted = soft ? paintSvgShadow(this.page, element, soft, opacity, context) : 'none';
		if (
			painted === 'none' &&
			soft?.kind === 'blur' &&
			!soft.spread &&
			!glow &&
			paintBlurredCopy(this.page, element, soft.sigma, opacity, context)
		)
			painted = 'replaced';
		const draw = () => this.#content(element, opacity);
		// A copy, such as a reflection, is neither read nor searched and has no links of its own.
		const content =
			element.localName === 'g' && element.getAttribute('aria-hidden') === 'true'
				? () =>
						this.page.captureTextLinks(() => {
							this.page.beginActualText('');
							draw();
							this.page.endMarked();
						})
				: draw;
		if (effects && paintShapeEffectChain(this.page, element, effects, opacity, context, content))
			painted = 'replaced';
		if (glow && painted === 'none') {
			this.degraded.add('glowApproximated');
			this.#glow = this.#glowWidth(element);
			opacity *= 0.5;
		} else if (filter && painted === 'none')
			this.degraded.add(shadow ? 'shadowBlurDropped' : 'filterDropped');
		if (painted === 'replaced') {
			if (wrap) this.page.restore();
			return;
		}
		const mask = fade ?? drawn?.();
		if (mask) this.page.maskedGroup(mask.box, mask.mask, content);
		else content();
		if (wrap) this.page.restore();
		if (glow) this.#glow = undefined;
	}
	/** The opacity fade a mask puts over an element, when it is one a PDF soft mask can hold. */
	#fadeMask(element: Element): ReturnType<typeof readFadeMask> {
		const id = this.allowPatterns ? urlId(element.getAttribute('mask')) : undefined;
		return id ? readFadeMask(this.#byId(id), (ref) => this.#byId(ref)) : undefined;
	}
	/**
	 * A mask that says itself (`data-mask`) whether its brightness or its opacity counts, with its area
	 * and content in the space of what it covers. Drawn when called; one that is not drawn exactly, in
	 * any way this converter knows of, is left out: it could hide what it should show.
	 */
	#drawnMask(element: Element): (() => ReturnType<typeof readFadeMask>) | undefined {
		const target = this.allowPatterns ? this.#byId(urlId(element.getAttribute('mask'))) : undefined;
		const kind = target?.localName === 'mask' && target.getAttribute('data-mask');
		if (!target || !kind) return undefined;
		return () => {
			const side = (name: string) => number(target.getAttribute(name));
			const { degraded } = this;
			const masking = this.#masking;
			let mask!: PdfSoftMask;
			this.degraded = new Set();
			this.#masking = true;
			try {
				this.page.paint(() => {
					mask = this.page.drawnMask(kind === 'alpha', () => {
						for (const child of childElements(target)) this.walk(child, 1);
					});
					if (this.degraded.size) throw new PdfFallback('mask that is not exact');
				});
			} catch (error) {
				if (!(error instanceof PdfFallback)) throw error;
				degraded.add('reflectionDropped');
				return undefined;
			} finally {
				this.degraded = degraded;
				this.#masking = masking;
			}
			return { box: [side('x'), side('y'), side('width'), side('height')], mask };
		};
	}
	/** What an element draws, inside its transform, clip and effects. */
	#content(element: Element, opacity: number): void {
		switch (element.localName) {
			case 'g': {
				const slot = this.slot && element.getAttribute('data-pdf-slot');
				if (slot) this.slot?.(slot, this.page);
				for (const child of childElements(element)) this.walk(child, opacity);
				break;
			}
			case 'svg':
				this.#nestedSvg(element, opacity);
				break;
			case 'path':
				this.#path(element, element.getAttribute('d') ?? '', opacity);
				break;
			case 'text':
				this.#text(element, opacity);
				break;
			case 'rect':
			case 'circle':
			case 'ellipse':
			case 'line':
			case 'polyline':
			case 'polygon': {
				const d = basicShapePath(element);
				if (d) this.#path(element, d, opacity);
				break;
			}
			case 'use':
			case 'image':
				this.#image(element, opacity);
				break;
			default:
				throw new PdfFallback(`<${element.localName}> element`);
		}
	}
	#text(element: Element, opacity: number): void {
		const { page, fonts, familyOf, letters } = this;
		if (!letters) return drawSvgText(page, element, opacity, fonts, familyOf);
		const byId = (id: string | undefined) => this.#byId(id);
		const onPath = letters.drawSvgTextOnPath(
			page,
			element,
			opacity,
			fonts,
			familyOf,
			byId,
			(run, frame) => letters.paintSvgLetters(page, element, run, byId, frame),
		);
		if (onPath) return;
		drawSvgText(page, element, opacity, fonts, familyOf, undefined, (target, text, run) =>
			letters.paintSvgLetters(target, text, run, byId),
		);
	}
	#nestedSvg(element: Element, opacity: number): void {
		const x = Number(element.getAttribute('x') ?? 0);
		const y = Number(element.getAttribute('y') ?? 0);
		const width = Number(element.getAttribute('width') ?? NaN);
		const height = Number(element.getAttribute('height') ?? NaN);
		const sized = [x, y, width, height].every(Number.isFinite);
		if (sized) {
			if (width <= 0 || height <= 0) return;
			const matrix = viewBoxMatrix(element, width, height);
			if (!matrix.every(Number.isFinite)) throw new PdfFallback('SVG viewport transform');
			this.page.save();
			if (x || y) this.page.concat([1, 0, 0, 1, x, y]);
			// Clip the viewport before mapping the cropped source coordinates into it.
			if (element.getAttribute('overflow') !== 'visible') {
				this.page.rect(0, 0, width, height);
				this.page.op('W n');
			}
			this.page.concat(matrix);
		}
		for (const child of childElements(element)) this.walk(child, opacity);
		if (sized) this.page.restore();
	}
	/** The dilation of a glow's filter, as a stroke width (the radius reaches `size / 2`). */
	#glowWidth(element: Element): number {
		const filter = this.#byId(urlId(element.getAttribute('filter')));
		const radius = number(
			(filter ? childElements(filter) : [])
				.find((child) => child.localName === 'feMorphology')
				?.getAttribute('radius') ?? null,
		);
		return Math.max(0, radius * 2);
	}
	#path(element: Element, d: string, alpha: number): void {
		const segments = parsePath(d);
		if (!segments) throw new PdfFallback('path data');
		if (!segments.length) return;
		const bounds = pathBounds(segments);
		const fillValue = resolveCurrentColor(element, inherited(element, 'fill') ?? '#000000');
		const pattern = this.#pattern(fillValue);
		const regions = pattern ? undefined : this.#regions(fillValue, bounds);
		const painted = pattern || regions ? null : this.#paint(fillValue, bounds, true);
		const gradient = painted && 'shading' in painted ? painted : undefined;
		const fill = gradient ? { r: 0, g: 0, b: 0, a: gradient.opacity } : (painted as Rgba | null);
		const strokeValue = resolveCurrentColor(element, inherited(element, 'stroke'));
		const along = this.#strokeGradient(
			strokeValue,
			bounds,
			number(inherited(element, 'stroke-width'), 1),
		);
		const tiled = along ? undefined : this.#regions(strokeValue, bounds);
		const tile =
			along || tiled || !this.#byId(urlId(strokeValue))?.hasAttribute('data-tile')
				? undefined
				: this.#pattern(strokeValue);
		const shaded = along ?? tiled ?? (tile && { opacity: 1 });
		const flat = shaded
			? { r: 0, g: 0, b: 0, a: shaded.opacity ?? 1 }
			: (this.#paint(strokeValue) as Rgba | null);
		// A glow is a halo: the shape's own colour, stroked wide.
		const stroke = this.#glow !== undefined ? (fill ?? flat) : flat;
		const fillOpacity = number(inherited(element, 'fill-opacity'), 1);
		const strokeOpacity = number(inherited(element, 'stroke-opacity'), 1);
		const width =
			this.#glow !== undefined
				? this.#glow + number(inherited(element, 'stroke-width'), 0)
				: number(inherited(element, 'stroke-width'), 1);
		const outline = stroke && width > 0 && alpha * stroke.a * strokeOpacity > 0;
		const join = this.#glow !== undefined ? 'round' : inherited(element, 'stroke-linejoin');
		const evenOdd = inherited(element, 'fill-rule') === 'evenodd';
		if (pattern && alpha * fillOpacity > 0) {
			this.page.save();
			if (alpha * fillOpacity < 1) this.page.alpha(alpha * fillOpacity);
			this.page.fillPattern(pattern.tile, pattern.matrices);
			for (const operator of pathOperators(segments)) this.page.op(operator);
			this.page.op(evenOdd ? 'f*' : 'f');
			this.page.restore();
		}
		if (regions && bounds)
			this.regions?.fillRegions(
				this.page,
				regions,
				{ segments, bounds, evenOdd, opacity: alpha * fillOpacity },
				this.pathPaint,
			);
		const line = outline && {
			width,
			...lineEnds(element),
			join: ['round', 'bevel'].indexOf(join ?? '') + 1,
		};
		this.page.save();
		// SVG's limit is 4 and PDF's 10, so only one that is given is written.
		const miter = join !== 'round' && line ? number(inherited(element, 'stroke-miterlimit')) : 0;
		if (miter >= 1) this.page.op(`${miter} M`);
		paintPdfPath(
			this.page,
			segments,
			{
				alpha,
				evenOdd,
				...(gradient
					? { shading: { ...gradient, opacity: gradient.opacity * fillOpacity } }
					: fill && { fill: { ...fill, a: fill.a * fillOpacity } }),
				...(line &&
					stroke &&
					!shaded && {
						stroke: { ...line, color: { ...stroke, a: stroke.a * strokeOpacity } },
					}),
			},
			this.pathPaint,
		);
		this.page.restore();
		const setPaint = along
			? () => this.page.strokeShading(mapShading(along.shading, this.pathPaint), along.matrices)
			: tile
				? () => this.page.strokePattern(tile.tile, tile.matrices)
				: tiled && this.regions?.regionStroke(this.page, tiled, this.pathPaint);
		if (setPaint && line && stroke) {
			const asked = alpha * stroke.a * strokeOpacity;
			const opacity = this.pathPaint?.mapOpacity?.(asked) ?? asked;
			const draw = () => {
				this.page.save();
				if (opacity < 1) this.page.alpha(1, opacity);
				setPaint();
				if (miter >= 1) this.page.op(`${miter} M`);
				this.page.lineStyle(line.width, line.cap, line.join, line.dash, line.phase);
				for (const operator of pathOperators(segments)) this.page.op(operator);
				this.page.op('S');
				this.page.restore();
			};
			if (along?.variableOpacity && bounds) {
				// A mitred corner reaches up to 10 half widths out (the PDF default limit), a cap one width.
				const reach = line.join === 0 ? line.width * 5 : line.width;
				const [x, y, w, h] = bounds;
				this.page.maskedGroup(
					[x - reach, y - reach, w + 2 * reach, h + 2 * reach],
					{ shading: along.shading, matrices: along.matrices },
					draw,
				);
			} else draw();
		}
		// Markers show without a stroke as well: the strands of a compound line have their own path.
		if (outline || !strokeValue || strokeValue === 'none') this.#markers(element, segments, alpha);
	}
	/** Set while a marker is drawn: its own shapes carry none, so a marker cannot hold itself. */
	#marking = false;
	#markers(element: Element, segments: readonly PathSegment[], alpha: number): void {
		if (this.#marking) return;
		for (const { marker, matrix } of placedMarkers(element, segments, this.#byId)) {
			this.page.save();
			this.page.concat(matrix);
			this.#marking = true;
			try {
				for (const child of childElements(marker)) this.walk(child, alpha);
			} finally {
				this.#marking = false;
			}
			this.page.restore();
		}
	}
	#image(element: Element, alpha: number): void {
		const href = imageHref(this.root, element);
		const resource = href ? this.images.get(href) : undefined;
		if (!resource) throw new PdfFallback('picture that could not be decoded');
		const w = number(element.getAttribute('width'), 0),
			h = number(element.getAttribute('height'), 0);
		if (!(w > 0 && h > 0)) return;
		const x = number(element.getAttribute('x')),
			y = number(element.getAttribute('y'));
		this.page.save();
		paintPdfImage(this.page, { width: w, height: h, x, y, alpha, image: resource });
		this.page.restore();
	}
}

/**
 * Convert the static page SVG to a PDF page `widthIn` x `heightIn` inches. Never throws for
 * unsupported content: it returns `fallback` reasons instead. Pass `loadSvgRegions(svg)` for a page
 * that may hold gradient regions; without it a page with some reports them as a `fallback`.
 */
export function convertSvgPage(
	svg: Element,
	widthIn: number,
	heightIn: number,
	images: ReadonlyMap<string, PdfImageResource>,
	fonts?: PdfFontSet,
	familyOf?: SvgFontFamilyMapper,
	regions?: SvgRegions,
): SvgPageConversion {
	const page = new PdfVectorPage(widthIn * 72, heightIn * 72);
	const converter = new Converter(
		svg,
		page,
		images,
		fonts,
		familyOf,
		true,
		true,
		undefined,
		regions,
	);
	try {
		// SVG user space is y-down inches: map it to PDF points, origin bottom left.
		page.concat([72, 0, 0, -72, 0, page.height]);
		for (const child of childElements(svg)) converter.walk(child, 1);
		return {
			page,
			fallback: [],
			degraded: [...converter.degraded].map((code) => PDF_SVG_NOTES[code]),
		};
	} catch (error) {
		if (error instanceof PdfFallback)
			return { fallback: [`Unsupported content: ${error.message}.`], degraded: [] };
		throw error;
	}
}

/**
 * Draw the children of one `<svg>` root into `page` in the page's current space (SVG user
 * units). Throws `PdfFallback` for content the vector path cannot represent, so a caller can
 * draw that subtree as a picture instead; returns what was simplified, as codes
 * (`PDF_SVG_NOTES` has their English). `regions` is as for `convertSvgPage`.
 */
export function drawSvgSubtree(
	page: PdfVectorPage,
	svg: Element,
	images: ReadonlyMap<string, PdfImageResource>,
	fonts?: PdfFontSet,
	alpha = 1,
	allowPathClip = true,
	pathPaint?: PdfPathPaintOptions,
	regions?: SvgRegions,
): PdfSvgNoteCode[] {
	const converter = new Converter(
		svg,
		page,
		images,
		fonts,
		undefined,
		allowPathClip,
		true,
		pathPaint,
		regions,
	);
	for (const child of childElements(svg)) converter.walk(child, alpha);
	return [...converter.degraded];
}

/**
 * Paints top-level SVG layers independently and keeps the layers the writer supports. `slot` paints
 * what the caller left room for (`SvgSlotPainter`). Pass `loadSvgLetters(svg)` for text that is
 * WordArt.
 */
export function drawSvgLayers(
	page: PdfVectorPage,
	svg: Element,
	images: ReadonlyMap<string, PdfImageResource>,
	fonts?: PdfFontSet,
	alpha = 1,
	familyOf?: SvgFontFamilyMapper,
	slot?: SvgSlotPainter,
	letters?: SvgLetters,
): { omitted: string[]; notes: string[] } {
	const converter = new Converter(svg, page, images, fonts, familyOf);
	converter.slot = slot;
	converter.letters = letters;
	const omitted: string[] = [];
	for (const child of childElements(svg)) {
		try {
			page.paint(() => converter.walk(child, alpha));
		} catch (error) {
			if (!(error instanceof PdfFallback)) throw error;
			converter.resetLayer();
			omitted.push(error.message);
		}
	}
	return { omitted, notes: [...converter.degraded].map((code) => PDF_SVG_NOTES[code]) };
}
