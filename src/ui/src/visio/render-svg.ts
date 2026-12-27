import {
	childScene,
	drawingOrder,
	getVisioPageLayers,
	projectPathData,
	resolveVisioPageVisibility,
	solidRender,
	type Scene,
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
import { fillPaint, linePaint } from './render-fill';
import { renderImage } from './render-image';
import { renderEmbeddedChart } from './render-embedded-chart';
import { renderForeignVectorShape } from './render-foreign-vector-shape';
import { ForeignVectorBudget } from 'ooxml-core/visio/ui';
import { RenderResources } from './render-resources';
import { applyArrowheads, type ArrowGlyph } from './arrowheads';
import { backgroundsUnder } from './render-background-fields';
import {
	assertViewableDocument,
	composeVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
	visioLineDashLengths,
	visioSvgStrokeStyle,
} from 'ooxml-core/visio/ui';
import { createTextLayoutBudget, type TextLayoutBudget } from './text-layout';
import { renderText } from './render-text';
import { renderShadow, type ShadowContext } from './render-shadow';
import { renderShapeEffects } from './render-effects';
import { flatContent, renderBevel, rotation3dWrapper } from './render-bevel';
import { renderSolid } from './render-solid';

const NS = 'http://www.w3.org/2000/svg';
export function svgElement<K extends keyof SVGElementTagNameMap>(name: K): SVGElementTagNameMap[K] {
	return document.createElementNS(NS, name);
}
export function safeColor(value: string, fallback = '#273c46'): string {
	return /^(#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\d.,%\s+-]+\))$/i.test(value) ? value : fallback;
}
export function matrix(value: VisioMatrix): string {
	return `matrix(${value.map((number) => (Number.isFinite(number) ? number : 0)).join(' ')})`;
}
export interface RenderResult {
	svg: SVGSVGElement;
	warnings: string[];
	dispose(): void;
}
export interface RenderOptions {
	/** Temporary render layers share live resources without selection semantics. */
	interactive?: boolean;
	/** Static output embeds rasters and omits viewer selection semantics. Prefer exportPageSvg for bounded serialization. */
	static?: boolean;
	/** Optional viewer display state. Export/print snapshot APIs deliberately use saved display. */
	layerVisibilityOverrides?: readonly LayerVisibilityOverride[];
}
interface RenderContext extends ShadowContext {
	nodes: number;
	textBudget: TextLayoutBudget;
	vectorBudget: ForeignVectorBudget;
	renderable: WeakMap<VisioShape, boolean>;
	visible: WeakMap<VisioShape, boolean> | undefined;
	interactive: boolean;
	static: boolean;
	/** Geometry paths with line jumps, for the connectors that cross another one. */
	jumps: Map<VisioShape, string[]>;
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
		pageHeight: page.height,
		defs,
		warnings: new Set(),
		resources: new RenderResources(options.static ? defs : undefined),
		nodes: 0,
		textBudget: createTextLayoutBudget(),
		vectorBudget: new ForeignVectorBudget(),
		renderable: new WeakMap(),
		visible,
		interactive: !options.static && options.interactive !== false,
		static: options.static === true,
		jumps: new Map(),
		drawn: new Map(),
		castCost: 0,
		boxes: new Map(),
	};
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
	return { svg, warnings: [...context.warnings], dispose: () => context.resources.dispose() };
}
function drawShape(
	shape: VisioShape,
	parent: SVGElement,
	context: RenderContext,
	pageId: string,
	parentTransform: VisioMatrix = VISIO_IDENTITY_TRANSFORM,
	scene?: Scene,
): void {
	if (!hasVisibleShapeContent(shape, context.visible, context.renderable)) return;
	if (++context.nodes > 50_000) {
		context.warnings.add(
			'Some drawing content was omitted because it exceeds the safe rendering node limit.',
		);
		return;
	}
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
	const own = () => {
		if (shown) drawOwn(shape, group, context, world, scene);
	};
	const children = () => {
		// The members of a group turned in 3-D are one scene with one camera.
		const inner = childScene(shape, world, scene);
		for (const child of drawingOrder(shape, inner))
			drawShape(child, group, context, pageId, world, inner);
	};
	context.drawn.set(shape, { paths: [], shown });
	const mode = shape.kind === 'group' ? shape.groupDisplayMode : undefined;
	if (mode === 0 || mode === 2) children();
	if (mode !== 0) own();
	if (mode !== 0 && mode !== 2) children();
	// A group that casts the shadow of all it draws lies on it as a whole.
	const shadow =
		title && shape.style.shadow?.group ? renderShadow(shape, world, context) : undefined;
	if (shadow) title!.after(shadow);
}
function drawOwn(
	shape: VisioShape,
	outer: SVGElement,
	context: RenderContext,
	world: VisioMatrix,
	scene: Scene | undefined,
): void {
	const { warnings, defs, resources } = context;
	// A 3-D rotation turns the shape's own drawing (and its text, unless kept flat) as one unit.
	const solid = solidRender(shape, world, scene);
	const turned = rotation3dWrapper(shape, solid);
	if (turned) {
		outer.append(turned);
		Object.assign(context.drawn.get(shape)!, { turned, bounds: solid?.bounds });
	}
	const group = turned ?? outer;
	// With projected outlines, text and pictures sit in a parallel-projected container.
	const upright = !solid?.member && shape.style.rotation3d?.keepTextFlat;
	const flat = solid && !upright ? flatContent(shape, solid) : group;
	const lineStyle = context.static ? visioSvgStrokeStyle(shape.style) : shape.style;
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
		hit.setAttribute('pointer-events', 'all');
		hit.setAttribute('vector-effect', 'non-scaling-stroke');
		flat.append(hit);
	}
	const fill = shape.geometry.some((geometry) => geometry.fill)
		? fillPaint(shape.style, defs, resources, world, context.pageHeight)
		: 'none';
	const stroke =
		shape.geometry.some((geometry) => geometry.stroke) && shape.style.linePattern !== 0
			? linePaint(lineStyle, defs, resources, world, context.pageHeight, [
					shape.width,
					shape.height,
				])
			: 'none';
	const paths = context.drawn.get(shape)!.paths;
	const arrows = new Map<SVGPathElement, readonly ArrowGlyph[]>();
	const jumps = context.jumps.get(shape);
	for (const [index, geometry] of shape.geometry.entries()) {
		if (++context.nodes > 50_000) {
			warnings.add(
				'Some drawing content was omitted because it exceeds the safe rendering node limit.',
			);
			return;
		}
		const path = svgElement('path');
		if (shape.style.fillPattern) path.setAttribute('shape-rendering', 'crispEdges');
		if (context.interactive) path.dataset.geometry = '';
		path.setAttribute(
			'd',
			(solid && projectPathData(geometry.path, solid.projection)) ||
				(jumps?.[index] ?? geometry.path),
		);
		if (jumps && context.interactive) path.dataset.lineJumps = '';
		path.setAttribute('fill', geometry.fill ? fill : 'none');
		path.setAttribute('fill-opacity', String(shape.style.fillOpacity));
		const stroked = geometry.stroke && shape.style.linePattern !== 0;
		path.setAttribute('stroke', stroked ? stroke : 'none');
		path.setAttribute('stroke-width', String(lineStyle.lineWidth));
		// On screen a stroke is at least one pixel (the canvas sets --vv-hairline); exports and
		// prints keep the saved width.
		if (context.interactive)
			path.style.strokeWidth = `max(${lineStyle.lineWidth}, var(--vv-hairline, 0))`;
		path.setAttribute('stroke-opacity', String(shape.style.lineOpacity));
		path.setAttribute('stroke-linejoin', 'round');
		path.setAttribute('stroke-linecap', shape.style.lineCap ?? 'round');
		if (stroked && shape.style.linePattern > 1) {
			const dash = visioLineDashLengths(lineStyle);
			if (dash) {
				path.setAttribute('stroke-dasharray', dash.join(' '));
			} else warnings.add('An unresolved line pattern is shown as a solid stroke.');
		}
		if (stroked && (lineStyle.startArrow || lineStyle.endArrow) && visioDrawsArrowheads(geometry))
			arrows.set(path, applyArrowheads(path, lineStyle, defs, warnings, resources, geometry.ends));
		group.append(path);
		paths.push(path);
	}
	const effects = renderShapeEffects(shape, paths, defs, world, arrows);
	for (const layer of effects.below) group.insertBefore(layer, paths[0]!);
	const shadow = shape.style.shadow?.group ? undefined : renderShadow(shape, world, context);
	if (shadow) group.insertBefore(shadow, effects.below[0] ?? paths[0]!);
	const bevel = renderBevel(shape, paths, defs, world, solid);
	if (bevel) group.append(bevel);
	let over: SVGGElement | undefined;
	if (solid) {
		const sides = renderSolid(
			shape,
			solid,
			paths
				.filter((path) => path.getAttribute('fill') !== 'none')
				.map((path) => path.getAttribute('d') ?? ''),
		);
		if (sides?.dataset.solid) over = sides;
		else if (sides) group.insertBefore(sides, paths[0] ?? null);
	}
	if (effects.geometryFilter) softenGeometry(paths, effects.geometryFilter);
	const raster = renderImage(shape, resources);
	if (raster) flat.append(raster);
	const chart = renderEmbeddedChart(shape);
	if (chart) flat.append(chart);
	const vector = renderForeignVectorShape(shape, context.vectorBudget);
	if (vector) flat.append(vector);
	if (!shape.text.hidden && shape.text.plainText)
		(upright ? outer : flat).append(renderText(shape.text, warnings, context.textBudget));
	if (
		shape.kind === 'foreign' &&
		!shape.image &&
		!shape.foreignVector &&
		!shape.embeddedObject &&
		!shape.oleObject
	)
		warnings.add('Embedded or foreign objects are not rendered in this build.');
	if (flat !== group) group.append(flat);
	if (over) outer.append(over);
}
/** Soft edges mask the shape's outlines together, so where two overlap no edge shows. */
function softenGeometry(paths: readonly SVGPathElement[], filter: string): void {
	const [first, ...rest] = paths;
	if (!first) return;
	if (!rest.length) {
		first.setAttribute('filter', filter);
		return;
	}
	const whole = svgElement('g');
	whole.dataset.softEdges = '';
	first.before(whole);
	whole.append(...paths);
	whole.setAttribute('filter', filter);
}
