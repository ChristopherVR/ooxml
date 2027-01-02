import { namedFaceRules } from './named-faces';
import {
	getVisioPageLayers,
	projectPathData,
	resolveVisioPageVisibility,
	type Point2,
	type VisioDocument,
	type VisioPage,
	type VisioShape,
	type VisioMatrix,
} from 'ooxml-core/visio';
import {
	layerOverrideMaps,
	hasVisibleShapeContent,
	EMPTY_LAYER_OVERRIDES,
	type LayerVisibilityOverride,
} from './viewer-layers';
import { visioDrawsArrowheads, visioLineJumpPaths } from 'ooxml-core/visio';
import { arrowPaint, fillPaint, linePaint } from './render-fill';
import { renderImage } from './render-image';
import { paintFilters, picturePainter } from './picture-filter';
import { renderEmbeddedChart } from './render-embedded-chart';
import { pictureFrame } from './render-picture-clip';
import { renderForeignVectorShape } from './render-foreign-vector-shape';
import {
	castsWhole,
	ForeignVectorBudget,
	childScene,
	drawSceneMembers,
	placedShadow,
	PICTURE_LINE_WIDTH,
	solidRender,
	type Scene,
	readVisioTransform,
	spentSoFar,
	type SolidBudget,
	visioCompoundBudget,
	visioSolidBudget,
	visioSolids,
	type VisioCompoundBudget,
} from 'ooxml-core/visio/ui';
import { RenderResources } from './render-resources';
import { applyArrowheads, type ArrowGlyph } from './arrowheads';
import { backgroundsUnder } from './render-background-fields';
import {
	assertViewableDocument,
	composeVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
	visioFillOutline,
	visioBoxPath,
	visioPathBox,
	visioSvgStrokeStyle,
} from 'ooxml-core/visio/ui';
import { createTextLayoutBudget, type TextLayoutBudget } from './text-layout';
import { NO_FLIP, renderText, TEXT_OMITTED, type TextFlip } from './render-text';
import { outlinePath, strandsPath, thinLine } from './render-outline';
import { clipBevel, drawFillPattern, drawPattern, markPath, takePointer } from './render-pattern';
import { castsText, renderShadow } from './render-shadow';
import type { ShadowContext } from './render-shadow-parts';
import { applyFilter, renderShapeEffects } from './render-effects';
import { renderGroupGlow, renderReflection } from './render-copies';
import { note } from './render-silhouette';
import { solidPainter } from './chart-painter';
import { flatContent, rotation3dWrapper } from './render-turn';

const NS = 'http://www.w3.org/2000/svg';
export function svgElement<K extends keyof SVGElementTagNameMap>(name: K): SVGElementTagNameMap[K] {
	return document.createElementNS(NS, name);
}
// Two pages in one document share their ids, wherever each of them was drawn (`export-svg.ts`).
let lastId = 1e11 + Math.floor(Math.random() * 8e11);
export const uniqueId = (name: string): string => `${name}-${++lastId}`;
export const lastUniqueId = (): number => lastId;
export function safeColor(value: string, fallback = '#273c46'): string {
	return /^(#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\d.,%\s+-]+\))$/i.test(value) ? value : fallback;
}
export function matrix(value: VisioMatrix): string {
	return `matrix(${value.map((number) => (Number.isFinite(number) ? number : 0)).join(' ')})`;
}
export interface RenderResult {
	svg: SVGSVGElement;
	warnings: string[];
	/**
	 * Settles when the pictures with a blur, sharpening or noise reduction show it: the page is drawn
	 * with the plain ones first. Absent when nothing is left to be worked out.
	 */
	ready?: Promise<void>;
	dispose(): void;
}
export interface RenderOptions {
	/** Temporary render layers share live resources without selection semantics. */
	interactive?: boolean;
	/** Static output embeds rasters and omits viewer selection semantics. Prefer exportPageSvg for bounded serialization. */
	static?: boolean;
	/**
	 * The caller keeps the CSS property `--vv-hairline` on the drawing at the width of a screen pixel in
	 * inches. Thin lines are then a pixel wide at every zoom; without it they keep their saved width.
	 * `--vv-pixel` can be that pixel as a CSS length, on a screen with more than one to a CSS pixel.
	 */
	zoomed?: boolean;
	/** Of a page drawn as a picture: the width of a pixel in inches, the least a line is drawn at. */
	hairline?: number | undefined;
	/**
	 * The least width of a line in an embedded metafile, in inches at the size it is shown. Default
	 * 0.25 pt (`PICTURE_LINE_WIDTH`); 0 keeps the widths the picture has, which can be too thin to see.
	 */
	pictureLineWidth?: number | undefined;
	/**
	 * @internal False shows each metafile as it is saved: an export without room for wider lines.
	 * A function is told when a metafile got them.
	 */
	widenPictures?: false | (() => void);
	/** Optional viewer display state. Export/print snapshot APIs deliberately use saved display. */
	layerVisibilityOverrides?: readonly LayerVisibilityOverride[];
	/** False leaves the blur, sharpening and noise reduction of pictures out, as in a small icon. */
	pictureFilters?: boolean;
	/** Hears a warning that comes after the page is drawn. */
	onWarning?: (message: string) => void;
}
interface RenderContext extends ShadowContext {
	textBudget: TextLayoutBudget;
	vectorBudget: ForeignVectorBudget;
	renderable: WeakMap<VisioShape, boolean>;
	visible: WeakMap<VisioShape, boolean> | undefined;
	interactive: boolean;
	zoomed: boolean;
	hairline: number | undefined;
	/** Geometry paths with line jumps, for the connectors that cross another one. */
	jumps: Map<VisioShape, string[]>;
	/** What the strands of compound lines may still take. */
	strands: VisioCompoundBudget;
	/** What bevels, depths and contours may still cost. */
	solids: SolidBudget;
}
/**
 * The most nodes of a page: 30,000 plain shapes, which take a group and a path each. The time to open
 * a page, to zoom and to select grows with it.
 */
const MAX_NODES = 60_000;
/** Said when a page has more nodes than are drawn: the shapes past them are missing. */
const CONTENT_OMITTED =
	'Some drawing content was omitted because it exceeds the safe rendering node limit.';
/** The warnings that shapes or their texts are missing from a drawn page, which its reader has to see. */
export const omissionsOf = (warnings: readonly string[]): string[] =>
	[CONTENT_OMITTED, TEXT_OMITTED].filter((omission) => warnings.includes(omission));
/** Counts a node about to be drawn for a page; false, with a notice, where it has no room for it. */
function admitNode(context: RenderContext): boolean {
	if (++context.nodes <= MAX_NODES) return true;
	context.warnings.add(CONTENT_OMITTED);
	return false;
}
const validatedDocuments = new WeakSet<VisioDocument>();

/** Record a controller-owned parsed document as already checked by `assertViewableDocument`. */
export function markValidatedDocument(document: VisioDocument): void {
	validatedDocuments.add(document);
}

/** Render a page when the caller (`ViewerCanvas`) may already have validated `model` via `ViewerController`. */
export function renderValidatedPage(
	model: VisioDocument,
	page: VisioPage,
	options: RenderOptions = {},
): RenderResult {
	return renderPageCore(model, page, options, validatedDocuments.has(model));
}

export function renderPage(
	model: VisioDocument,
	page: VisioPage,
	options: RenderOptions = {},
): RenderResult {
	return renderPageCore(model, page, options, false);
}

function renderPageCore(
	model: VisioDocument,
	page: VisioPage,
	options: RenderOptions,
	skipValidation: boolean,
): RenderResult {
	if (!skipValidation) assertViewableDocument(model);
	if (!model.pages.includes(page))
		throw new Error('The selected page does not belong to this document.');
	const overrides = layerOverrideMaps(
		model,
		options.layerVisibilityOverrides ?? EMPTY_LAYER_OVERRIDES,
	);
	const visible = overrides.size ? new WeakMap<VisioShape, boolean>() : undefined;
	const pages = backgroundsUnder(model, page, getVisioPageLayers(model, page.id));
	for (const source of visible ? pages : []) {
		const layerVisibilityOverrides = overrides.get(source.id);
		for (const entry of resolveVisioPageVisibility(
			source,
			layerVisibilityOverrides ? { layerVisibilityOverrides } : {},
		))
			visible!.set(entry.shape, !entry.hidden);
	}
	const svg = svgElement('svg');
	if (!options.static) svg.classList.add('paper');
	svg.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns', NS);
	if (options.static)
		svg.setAttributeNS(
			'http://www.w3.org/2000/xmlns/',
			'xmlns:xlink',
			'http://www.w3.org/1999/xlink',
		);
	svg.setAttribute('viewBox', `0 0 ${page.width} ${page.height}`);
	svg.setAttribute('role', options.static ? 'img' : 'group');
	svg.setAttribute('aria-label', page.accessibilityTitle || page.name);
	if (page.alternativeText) svg.setAttribute('aria-description', page.alternativeText);
	const title = svgElement('title');
	title.textContent = page.accessibilityTitle || page.name;
	svg.append(title);
	if (page.alternativeText) {
		const description = svgElement('desc');
		description.textContent = page.alternativeText;
		svg.append(description);
	}
	const defs = svgElement('defs');
	svg.append(defs);
	const root = svgElement('g');
	root.setAttribute('transform', `translate(0 ${page.height}) scale(1 -1)`);
	svg.append(root);
	const context: RenderContext = {
		page: [page.width, page.height],
		pageHeight: page.height,
		defs,
		warnings: new Set(),
		resources: new RenderResources(
			options.static ? defs : undefined,
			!options.static && options.pictureFilters !== false,
		),
		nodes: 0,
		textBudget: createTextLayoutBudget(),
		vectorBudget: new ForeignVectorBudget(),
		renderable: new WeakMap(),
		visible,
		interactive: !options.static && options.interactive !== false,
		zoomed: options.zoomed === true,
		hairline: options.hairline,
		static: options.static === true,
		jumps: new Map(),
		strands: visioCompoundBudget(),
		solids: visioSolidBudget(pages),
		drawn: new Map(),
		castCost: 0,
		copied: 0,
		area: 0,
		shade: 0,
		cut: 0,
	};
	// No line of a page drawn as a picture is thinner than its pixels.
	if (options.widenPictures) context.resources.onWidened = options.widenPictures;
	context.resources.pictureLineWidth =
		options.widenPictures === false
			? 0
			: Math.max(options.pictureLineWidth ?? PICTURE_LINE_WIDTH, options.hairline ?? 0);
	try {
		for (const layer of pages) {
			// Each page (and background page) jumps by its own LineJumpCode and style.
			context.jumps = visioLineJumpPaths(layer);
			for (const shape of layer.shapes) drawShape(shape, root, context, layer.id);
		}
	} catch (error) {
		context.resources.dispose();
		throw error;
	}
	if (context.interactive) {
		const first = svg.querySelector<SVGGElement>('[data-shape-id]');
		first?.setAttribute('tabindex', '0');
	}
	if (context.static) {
		const families = [...svg.querySelectorAll('[font-family]')].map((node) =>
			node.getAttribute('font-family')!,
		);
		const rules = namedFaceRules(new Set(families));
		if (rules) {
			const style = svgElement('style');
			style.textContent = rules;
			defs.append(style);
		}
	}
	const { resources, warnings } = context;
	const ready = paintFilters(resources, warnings, options.onWarning);
	return {
		svg,
		warnings: [...warnings],
		...(ready && { ready }),
		dispose: () => resources.dispose(),
	};
}
function drawShape(
	shape: VisioShape,
	parent: SVGElement,
	context: RenderContext,
	pageId: string,
	parentTransform: VisioMatrix = VISIO_IDENTITY_TRANSFORM,
	scene?: Scene,
	parentFlip: TextFlip = NO_FLIP,
): void {
	if (!hasVisibleShapeContent(shape, context.visible, context.renderable)) return;
	if (!admitNode(context)) return;
	// A group its layers hide draws nothing itself; it only places the members that still show.
	const shown = context.visible?.get(shape) ?? !shape.hidden;
	const label = shown && !shape.text.hidden ? shape.text.plainText : '';
	const description = shown ? shape.alternativeText : undefined;
	const group = svgElement('g');
	group.setAttribute('transform', matrix(shape.transform));
	if (context.interactive) {
		group.dataset.shapeId = shape.id;
		group.dataset.shapeName = shape.name;
		group.dataset.pageId = pageId;
		group.setAttribute('role', shape.kind === 'group' ? 'group' : 'button');
		group.setAttribute('tabindex', '-1');
		group.setAttribute(
			'aria-label',
			(shown && shape.accessibilityTitle) ||
				description ||
				label ||
				shape.name ||
				`Shape ${shape.id}`,
		);
		if (description) group.setAttribute('aria-description', description);
	}
	const title = shown ? svgElement('title') : undefined;
	if (title) {
		// Visio shows the Comment cell as the shape's ScreenTip.
		title.textContent = shape.screenTip || shape.accessibilityTitle || label || shape.name;
		group.append(title);
	}
	if (description) {
		const node = svgElement('desc');
		node.textContent = description;
		group.append(node);
	}
	parent.append(group);
	const world = composeVisioTransform(parentTransform, shape.transform);
	// A flip in a flipped group cancels out.
	const flip = { x: parentFlip.x !== !!shape.flipX, y: parentFlip.y !== !!shape.flipY };
	// Only the outer turned group sets a camera. Its drawing, members and glow use it together.
	const centre = scene ? undefined : visioSolids()?.sceneCentre(shape, world, flip);
	const inner = childScene(shape, world, scene, centre);
	const own = () => {
		if (shown) drawOwn(shape, group, context, world, scene, flip, centre);
	};
	const children = () => {
		if (!shape.children.length) return;
		drawSceneMembers(
			shape,
			inner,
			context.visible,
			(child, view) => drawShape(child, group, context, pageId, world, view, flip),
			(child, view) => {
				const body = solidPainter(child, true, group)?.drawBehind(child, world, view, context);
				if (body) group.append(body);
				return !!body;
			},
		);
	};
	context.drawn.set(shape, { paths: [], shown });
	const before = spentSoFar(context);
	// A group without its own DisplayMode takes Visio's default, 2: its shape and text go in front.
	const mode = shape.kind === 'group' ? (shape.groupDisplayMode ?? 2) : 1;
	if (mode !== 1) children();
	if (mode !== 0) own();
	if (mode === 1) children();
	// Visio paints nothing at all of a group with an effect and DisplayMode 0; its members stay here.
	const whole = shown && mode !== 0;
	if (whole) renderGroupGlow(shape, group, world, context, inner);
	// A group that casts the shadow of all it draws lies on it as a whole.
	const shadow = title && castsWhole(shape) ? renderShadow(shape, world, context) : undefined;
	if (shadow && shape.style.shadow!.inner) group.append(shadow);
	else if (shadow) title!.after(shadow);
	if (whole) renderReflection(shape, group, world, context, before);
}
function drawOwn(
	shape: VisioShape,
	outer: SVGElement,
	context: RenderContext,
	world: VisioMatrix,
	scene: Scene | undefined,
	flip: TextFlip,
	centre?: Point2,
): void {
	const { warnings, defs, resources } = context;
	// A 3-D rotation turns the shape's own drawing (and its text, unless kept flat) as one unit.
	const solid = solidRender(shape, world, scene, centre);
	const turned = rotation3dWrapper(shape, solid, world, centre);
	const group = turned ?? outer;
	const flat = solid ? flatContent(shape, solid) : group;
	if (turned) {
		outer.append(turned);
		Object.assign(context.drawn.get(shape)!, {
			turned,
			bounds: solid?.bounds,
			shadow:
				solid && shape.style.shadow && placedShadow(world, shape.style.shadow, { shape, solid }),
			plane: flat.getAttribute('transform'),
		});
	}
	const source = (shape.image && picturePainter()?.unfilteredShape(shape)) ?? shape;
	const painter = solidPainter(source, !!solid, group);
	const relief = painter?.drawSolid(source, solid, world, context);
	// In its light a solid has other colors.
	const { style, geometry: sections } = relief ?? shape;
	// A member keeps its own KeepTextFlat setting even under a group's camera. Pictures always turn.
	const upright = shape.style.rotation3d?.keepTextFlat;
	const textParent = upright ? outer : flat;
	const lineStyle = context.static ? visioSvgStrokeStyle(style) : style;
	// A paint-free text box needs its text bounds as a pointer target, including gaps between glyphs.
	if (
		context.interactive &&
		!shape.text.hidden &&
		shape.text.plainText &&
		!shape.geometry.some(
			(geometry) =>
				(geometry.fill && shape.style.fill !== 'none') ||
				(geometry.stroke && shape.style.linePattern !== 0),
		)
	) {
		const hit = svgElement('rect');
		hit.dataset.textHit = '';
		hit.setAttribute('transform', matrix(shape.text.transform));
		hit.setAttribute('width', String(shape.text.width));
		hit.setAttribute('height', String(shape.text.height));
		hit.setAttribute('fill', 'transparent');
		takePointer(hit, 'all');
		hit.setAttribute('vector-effect', 'non-scaling-stroke');
		textParent.append(hit);
	}
	// A picture without visible geometry is still selectable after its image becomes a surface.
	if (context.interactive && relief?.paintedPicture) {
		const hit = svgElement('path');
		const frame = pictureFrame(shape);
		hit.dataset.pictureHit = '';
		hit.setAttribute('d', (solid && projectPathData(frame, solid.projection)) || frame);
		hit.setAttribute('fill-rule', 'evenodd');
		hit.setAttribute('fill', 'none');
		hit.setAttribute('stroke-width', '0');
		takePointer(hit, 'all');
		group.append(hit);
	}
	// The shadow goes right after this, beneath all the shape draws.
	const last = group.lastElementChild;
	const fill = sections.some((geometry) => geometry.fill)
		? fillPaint(style, defs, resources, world, context.pageHeight)
		: 'none';
	const linePage = [
		lineStyle,
		defs,
		resources,
		world,
		context.pageHeight,
		[shape.width, shape.height],
	] as const;
	const stroke =
		sections.some((geometry) => geometry.stroke) && style.linePattern !== 0
			? linePaint(...linePage)
			: 'none';
	const paths: SVGPathElement[] = [],
		outlines: SVGPathElement[] = [],
		/** The area and the outlines themselves, without what is drawn along them. */
		bases: SVGPathElement[] = [],
		/** The repeats of a custom line and of its ends, which lie over a solid. */
		custom = new Set<SVGPathElement>();
	const drawing = context.drawn.get(shape)!;
	const arrows = new Map<SVGPathElement, readonly ArrowGlyph[]>();
	const jumps = context.jumps.get(shape);
	/** Remembers how an outline lies at the back of a solid. */
	const withRear = (path: SVGPathElement, d: string) =>
		solid?.rear ? note(path, { rear: () => projectPathData(d, solid.rear!) }) : path;
	const pathData = (geometry: VisioShape['geometry'][number], index: number) =>
		(solid && projectPathData(geometry.pattern?.path ?? geometry.path, solid.projection)) ||
		(geometry.pattern?.path ?? jumps?.[index] ?? geometry.path);
	// Visio fills all geometry sections of a shape as one area: where they overlap they cut holes.
	// The area is painted first and every section keeps its own stroke, on top of all fills.
	const filled = sections.flatMap((geometry, index) => {
		if (!geometry.fill) return [];
		const path = jumps?.[index] ?? geometry.path;
		return [{ path, outline: visioFillOutline(path) }];
	});
	const patternFill = sections.find((geometry) => geometry.pattern?.fill)?.pattern?.fill;
	const compound =
		!!patternFill ||
		(fill !== 'none' &&
			filled.length > 0 &&
			(sections.length > 1 || filled[0]!.outline !== filled[0]!.path));
	if (compound) {
		context.nodes++;
		const outline = filled.map((section) => section.outline).join(' ');
		const area = outlinePath(
			(solid && projectPathData(outline, solid.projection)) || outline,
			style,
			fill,
			'none',
			context,
		);
		area.setAttribute('fill-rule', 'evenodd');
		withRear(area, outline);
		// Not an outline to mark a selection on: it also runs where the shape has no line.
		if (context.interactive) area.dataset.geometry = 'area';
		if (patternFill) {
			const drawn = drawFillPattern(area, patternFill, outline, style, context, world, solid);
			context.nodes += drawn.paths.length;
			group.append(...drawn.paths);
			paths.push(...drawn.paths);
			outlines.push(drawn.outline);
		} else {
			outlines.push(area);
			drawing.paths.push(area);
		}
		group.append(area);
		paths.push(area);
		bases.push(area);
	}
	for (const [index, geometry] of sections.entries()) {
		if (!admitNode(context)) return;
		const stroked = geometry.stroke && style.linePattern !== 0;
		const path = outlinePath(
			pathData(geometry, index),
			style,
			geometry.fill && !compound ? fill : 'none',
			stroked ? stroke : 'none',
			context,
			!!geometry.pattern,
		);
		if (geometry.fill && !compound) path.setAttribute('fill-rule', 'evenodd');
		withRear(path, geometry.pattern?.path ?? geometry.path);
		if (context.interactive) {
			path.dataset.geometry = '';
			if (jumps) path.dataset.lineJumps = '';
		}
		bases.push(path);
		const apart: SVGPathElement[] = [];
		if (stroked && (lineStyle.startArrow || lineStyle.endArrow) && visioDrawsArrowheads(geometry))
			arrows.set(
				path,
				applyArrowheads(
					path,
					lineStyle,
					defs,
					warnings,
					resources,
					geometry.ends,
					!!geometry.pattern,
					apart,
					arrowPaint(stroke, ...linePage),
				),
			);
		const strands =
			stroked && !geometry.pattern?.line
				? strandsPath(path, lineStyle, stroke, context)
				: undefined;
		const drawn = drawPattern(path, geometry, context, world, strands, solid);
		for (const node of drawn.repeats) custom.add(node);
		if (strands && context.zoomed) drawn.paths.push(thinLine(path, lineStyle, stroke));
		drawn.paths.push(...apart);
		context.nodes += drawn.paths.length - 1;
		group.append(...drawn.paths);
		paths.push(...drawn.paths);
		outlines.push(...drawn.outlines);
		drawing.paths.push(...drawn.shadow);
		for (const path of drawn.line) (drawing.line ??= new Set()).add(path);
	}
	const reaches = [...arrows.values()]
		.flat()
		.map(({ path }) => visioPathBox(path, VISIO_IDENTITY_TRANSFORM));
	drawing.reach = Math.max(0, ...reaches.map((box) => (box ? box[2] - box[0] : 0)));
	for (const [path, glyphs] of arrows) note(path, { arrows: glyphs });
	drawing.arrows = arrows;
	const effects = renderShapeEffects(shape, outlines, defs, world, arrows, context, solid);
	if (effects.geometryFilter) drawing.soft = effects.geometryFilter;
	const glow = effects.glow?.draw(safeColor(shape.style.glow!.color, '#000000'));
	if (glow) {
		drawing.glow = effects.glow!;
		group.insertBefore(glow, paths[0]!);
	}
	if (relief?.hidden) {
		for (const path of paths) {
			if (custom.has(path)) continue;
			// The parts of the solid show the shape; the path stays for the pointer, and a copy for its marks.
			path.setAttribute('visibility', 'hidden');
			for (const side of ['start', 'end']) path.removeAttribute(`marker-${side}`);
		}
		for (const path of context.interactive ? bases : []) {
			takePointer(path, 'all');
			const mark = markPath(path);
			path.after(mark);
			paths.push(mark);
		}
	}
	let over: SVGGElement | undefined;
	const layers = relief && painter?.drawLayers(relief, fill, stroke, context);
	if (layers) {
		layers.dataset.bevelType = String(style.bevel?.type ?? 0);
		if (patternFill && !solid) clipBevel(layers, patternFill, relief?.matrix, context);
		group.append(layers, ...custom);
	}
	if (relief?.matrix)
		for (const path of paths) {
			const own = readVisioTransform(path.getAttribute('transform'));
			path.setAttribute('transform', matrix(composeVisioTransform(relief.matrix, own)));
		}
	if (relief?.body) {
		if (relief.away) over = relief.body;
		else group.insertBefore(relief.body, paths[0] ?? null);
	}
	if (effects.geometryFilter)
		softenGeometry(
			[...paths.filter((path) => path.dataset.geometry !== 'mark'), ...(layers ? [layers] : [])],
			effects.geometryFilter,
		);
	let raster: SVGGElement | undefined;
	const painted = relief?.paintedPicture;
	const wire = painted === 'wire';
	if (layers && painted && !wire) {
		const { x, y, width, height } = painted;
		layers.dataset.bevelPicture = '';
		note(layers, { frame: () => visioBoxPath([x, y, x + width, y + height]) });
	} else if (!wire && !relief?.backPicture) {
		raster = renderImage(shape, resources, relief?.pictureLight);
		if (raster) flat.append(raster);
		if (relief?.pictureOverlay) {
			const overlay = painter?.drawLayers(
				{ layers: [relief.pictureOverlay] },
				fill,
				stroke,
				context,
			);
			if (overlay) flat.append(overlay);
		}
	}
	const chart = renderEmbeddedChart(shape);
	if (chart) flat.append(note(chart, { frame: () => pictureFrame(shape) }));
	const vector = renderForeignVectorShape(shape, context.vectorBudget, context);
	if (vector) flat.append(vector);
	if (relief?.pictureShadow) drawing.pictureShadow = relief.pictureShadow;
	const copyPicture = shape.image && !wire && !drawing.pictureShadow;
	if (copyPicture || chart || vector)
		drawing.pictures = () => {
			// Visio casts the shadow of the picture without its bevel. Keep the source only if needed.
			if (copyPicture && !raster) {
				raster = renderImage(shape, resources);
				if (raster) defs.append(raster);
			}
			return [copyPicture ? raster : undefined, chart, vector].filter((picture) => !!picture);
		};
	let words: SVGGElement | undefined;
	if (!shape.text.hidden && shape.text.plainText) {
		drawing.text = words = renderText(shape.text, warnings, context.textBudget, flip);
		textParent.append(words);
	}
	if (
		shape.kind === 'foreign' &&
		!shape.image &&
		!shape.foreignVector &&
		!shape.embeddedObject &&
		!shape.oleObject
	)
		warnings.add('Embedded or foreign objects are not rendered in this build.');
	if (solid && flat.hasChildNodes()) {
		group.append(flat);
		painter?.converge(shape, solid, flat, upright ? undefined : words, context);
	}
	const back = relief?.backPicture;
	if (over && !back?.underWalls) outer.append(over);
	if (back) {
		raster = renderImage(shape, resources, relief.pictureLight);
		if (raster) {
			const rear = flatContent(shape, back.solid);
			rear.append(raster);
			outer.append(rear);
			painter?.converge(shape, back.solid, rear, undefined, context);
		}
	}
	if (over && back?.underWalls) outer.append(over);
	const shadow = castsWhole(shape) ? undefined : renderShadow(shape, world, context);
	if (!shadow) return;
	const { text } = drawing;
	if (!shape.style.shadow!.inner) {
		if (last) last.after(shadow);
		else group.prepend(shadow);
	}
	// An inner one lies on the shape, but the text of a filled one lies on that.
	else if (text?.parentNode === group && !castsText(shape)) text.before(shadow);
	else group.append(shadow);
}
/** Soft edges mask the shape's outlines together, so where two overlap no edge shows. */
function softenGeometry(paths: readonly SVGGraphicsElement[], filter: SVGFilterElement): void {
	const [first, ...rest] = paths;
	if (!first) return;
	if (!rest.length) {
		applyFilter(first, filter);
		return;
	}
	const whole = svgElement('g');
	whole.dataset.softEdges = '';
	first.before(whole);
	whole.append(...paths);
	applyFilter(whole, filter);
}
