import {
	type VisioGeometry,
	type VisioMatrix,
	type VisioPatternPaint,
	type VisioStyle,
} from 'ooxml-core/visio';
import type { VisioLineContext } from 'ooxml-core/visio/ui';
import { fillPaint } from './render-fill';
import { outlinePath } from './render-outline';
import type { RenderResources } from './render-resources';
import { note } from './render-silhouette';
import { safeColor, svgElement, uniqueId } from './render-svg';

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
): { paths: SVGPathElement[]; outline: SVGPathElement } {
	const clip = svgElement('clipPath');
	clip.id = uniqueId('visio-pattern');
	const edge = svgElement('path');
	edge.setAttribute('d', clipped);
	edge.setAttribute('clip-rule', 'evenodd');
	clip.append(edge);
	context.defs.append(clip);
	const paths = drawPaints(paints, context, world);
	for (const [index, node] of paths.entries()) {
		node.setAttribute('clip-path', `url(#${clip.id})`);
		note(node, { fills: index ? '' : clipped });
	}
	const outline = svgElement('path');
	outline.setAttribute('d', clipped);
	outline.setAttribute('fill', safeColor(style.fill, '#fff'));
	outline.setAttribute('fill-rule', 'evenodd');
	area.setAttribute('fill', 'none');
	if (context.interactive) takePointer(area, 'all');
	return { paths, outline };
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
): DrawnGeometry {
	if (!pattern?.line && !pattern?.over && !strands)
		return { paths: [base], outlines: [base], shadow: [base], line: [] };
	const above = [
		...(strands ? [strands] : drawPaints(pattern?.line, context, world)),
		...drawPaints(pattern?.over, context, world),
	];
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
	return { paths, outlines: drawn, shadow: drawn, line: above };
}
