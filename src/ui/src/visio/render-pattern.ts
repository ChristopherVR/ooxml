import {
	projectPathData,
	type Projection,
	type VisioGeometry,
	type VisioMatrix,
	type VisioPatternPaint,
	type VisioStyle,
} from 'ooxml-core/visio';
import {
	invertVisioTransform,
	planeMatrix,
	readVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
	visioPathBox,
	type SolidRender,
	type VisioLineContext,
} from 'ooxml-core/visio/ui';
import { fillPaint } from './render-fill';
import { outlinePath } from './render-outline';
import type { RenderResources } from './render-resources';
import { note } from './render-silhouette';
import { matrix, safeColor, svgElement, uniqueId } from './render-svg';

/**
 * Lets an unpainted part take the pointer where it is drawn, but not where a reflection shows it
 * again: there `--visio-hit` is `none`.
 */
export const takePointer = (node: SVGElement, how: 'all' | 'stroke'): void =>
	node.style.setProperty('pointer-events', `var(--visio-hit, ${how})`);

/** What one geometry section draws: all of its paths, and those its effects follow. */
export interface DrawnGeometry {
	paths: SVGPathElement[];
	outlines: SVGPathElement[];
	shadow: SVGPathElement[];
	/** The repeats of a custom line and its ends, which are as strong as the line. */
	line: SVGPathElement[];
	/** Of these the custom ones, which lie over the solid of a shape in 3-D. */
	repeats: SVGPathElement[];
}
type PatternContext = VisioLineContext & {
	interactive: boolean;
	warnings: Set<string>;
	defs: SVGDefsElement;
	resources: RenderResources;
	pageHeight: number;
};

const drawPaints = (
	paints: readonly VisioPatternPaint[] = [],
	context: PatternContext,
	world: VisioMatrix,
): SVGPathElement[] =>
	paints.map(({ path: d, evenOdd, style }) => {
		const node = outlinePath(
			d,
			style,
			fillPaint(style, context.defs, context.resources, world, context.pageHeight),
			style.linePattern ? safeColor(style.lineColor) : 'none',
			context,
		);
		if (evenOdd) node.setAttribute('fill-rule', 'evenodd');
		return node;
	});

/** The most characters of clips that the repeats of one fill may have of their own. */
const MAX_CLIPS = 500_000;
/**
 * Lays the paints of a pattern on a shape in 3-D. A perspective moves each point of a plain outline; a
 * gradient, a hatch or a picture, of which each repeat has its own, takes the matrix that is right at
 * its middle.
 */
function layOn(
	nodes: readonly SVGPathElement[],
	paints: readonly VisioPatternPaint[],
	solid: SolidRender | undefined,
): void {
	if (!solid) return;
	const { projection } = solid;
	for (const [index, node] of nodes.entries()) {
		const { style, path } = paints[index]!;
		const flat = projection.perspective && !style.fillGradient && !style.fillPattern;
		const moved = flat && projectPathData(node.getAttribute('d')!, projection);
		if (moved) {
			node.setAttribute('d', moved);
			continue;
		}
		const box = projection.perspective ? visioPathBox(path, VISIO_IDENTITY_TRANSFORM) : undefined;
		const [left, bottom, right, top] = box ?? [0, 0, 0, 0];
		node.setAttribute(
			'transform',
			matrix(planeMatrix({ width: left + right, height: bottom + top }, solid)),
		);
	}
}

/**
 * The repeats of a custom fill pattern, clipped to all a shape fills. They stand for the paint of
 * `area`, which stays for the pointer. `outline` is what glow and reflection take for them; Visio
 * leaves the fill out of the shadow.
 */
export function drawFillPattern(
	area: SVGPathElement,
	paints: readonly VisioPatternPaint[],
	clipped: string,
	style: VisioStyle,
	context: PatternContext,
	world: VisioMatrix,
	solid?: SolidRender,
): { paths: SVGPathElement[]; outline: SVGPathElement } {
	const clips = new Map<string, string>();
	const clipTo = (d: string) => {
		let id = clips.get(d);
		if (id) return id;
		const clip = svgElement('clipPath');
		id = clip.id = uniqueId('visio-pattern');
		const edge = svgElement('path');
		edge.setAttribute('d', d);
		edge.setAttribute('clip-rule', 'evenodd');
		clip.append(edge);
		context.defs.append(clip);
		clips.set(d, id);
		return id;
	};
	const shown = (solid && projectPathData(clipped, solid.projection)) || clipped;
	const paths = drawPaints(paints, context, world);
	layOn(paths, paints, solid);
	const each = solid?.projection.perspective && shown.length * paths.length < MAX_CLIPS;
	/** The matrix of a node moves its clip as well, and with a perspective only roughly to its place. */
	const under = (node: SVGPathElement): string => {
		if (!node.hasAttribute('transform')) return shown;
		const back = each && invertVisioTransform(readVisioTransform(node.getAttribute('transform')));
		if (!back) return clipped;
		const { projection } = solid!;
		const point: Projection['point'] = (...at) => {
			const { x, y } = projection.point(...at);
			return {
				x: back[0] * x + back[2] * y + back[4],
				y: back[1] * x + back[3] * y + back[5],
			};
		};
		return projectPathData(clipped, { ...projection, point }) ?? clipped;
	};
	for (const [index, node] of paths.entries()) {
		const area = under(node);
		node.setAttribute('clip-path', `url(#${clipTo(area)})`);
		note(node, { fills: index ? '' : area });
	}
	const outline = svgElement('path');
	outline.setAttribute('d', shown);
	outline.setAttribute('fill', safeColor(style.fill, '#fff'));
	outline.setAttribute('fill-rule', 'evenodd');
	area.setAttribute('fill', 'none');
	if (context.interactive) takePointer(area, 'all');
	return { paths, outline };
}

/** Leaves a bevel out where the pattern of the fill under it has gaps, as far as that is known. */
export function clipBevel(
	layers: SVGGElement,
	paints: readonly VisioPatternPaint[],
	place: VisioMatrix | undefined,
	{ defs }: PatternContext,
): void {
	// The outline of a pen is not known, and that of several areas may have holes.
	if (paints.some(({ evenOdd, style }) => evenOdd || style.linePattern || style.fill === 'none'))
		return;
	const clip = svgElement('clipPath');
	clip.id = uniqueId('visio-pattern');
	const shown = svgElement('path');
	shown.setAttribute('d', paints.map(({ path }) => path).join(''));
	if (place) shown.setAttribute('transform', matrix(place));
	clip.append(shown);
	defs.append(clip);
	layers.setAttribute('clip-path', `url(#${clip.id})`);
}

/** A copy of an outline that is not painted itself, for the marks of the canvas. */
export function markPath(base: SVGPathElement): SVGPathElement {
	const mark = svgElement('path');
	mark.dataset.geometry = 'mark';
	mark.setAttribute('d', base.getAttribute('d')!);
	mark.setAttribute('fill', 'none');
	mark.setAttribute('stroke-width', '0.025');
	mark.setAttribute('pointer-events', 'none');
	return mark;
}

/**
 * Adds the custom line pattern and line ends of a geometry above its own path `base`. `base` stays for
 * the pointer, and a copy that the canvas styles can colour lies on top for the selection, the keyboard
 * focus and a connector's target.
 */
export function drawPattern(
	base: SVGPathElement,
	{ pattern }: VisioGeometry,
	context: PatternContext,
	world: VisioMatrix,
	/** The strands of a compound line, in place of the line of `base`. */
	strands?: SVGPathElement,
	solid?: SolidRender,
): DrawnGeometry {
	if (!pattern?.line && !pattern?.over && !strands)
		return { paths: [base], outlines: [base], shadow: [base], line: [], repeats: [] };
	const paints = [...((!strands && pattern?.line) || []), ...(pattern?.over ?? [])];
	const repeats = drawPaints(paints, context, world);
	layOn(repeats, paints, solid);
	const above = [...(strands ? [strands] : []), ...repeats];
	const drawn = [base, ...above];
	if (pattern?.line || strands) {
		base.setAttribute('stroke', 'none');
		// Unpainted parts still take the pointer.
		if (context.interactive)
			takePointer(base, base.getAttribute('fill') === 'none' ? 'stroke' : 'all');
	}
	const paths = [...drawn];
	if (context.interactive) {
		paths.push(markPath(base));
	}
	return { paths, outlines: drawn, shadow: drawn, line: above, repeats };
}
