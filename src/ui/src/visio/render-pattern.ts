import type { VisioGeometry, VisioMatrix, VisioPatternPaint, VisioStyle } from 'ooxml-core/visio';
import { fillPaint } from './render-fill';
import { outlinePath } from './render-outline';
import type { RenderResources } from './render-resources';
import { safeColor, svgElement } from './render-svg';

let clipId = 0;

/** What one geometry section draws: all of its paths, and those its effects follow. */
export interface DrawnGeometry {
	paths: SVGPathElement[];
	outlines: SVGPathElement[];
	/** Without the fill of a custom fill pattern, whose shadow Visio leaves out. */
	shadow: SVGPathElement[];
	/** The repeats of a custom line and its ends, which are as strong as the line. */
	line: SVGPathElement[];
}

/**
 * Adds a geometry's custom patterns around its own path `base`: fill repeats below it, clipped to
 * the geometry, and line repeats and line ends above. `base` stays for the pointer, and a copy that the
 * canvas styles can colour lies on top for the selection, the keyboard focus and a connector's target.
 */
export function drawPattern(
	base: SVGPathElement,
	{ pattern, fill: filled, path }: VisioGeometry,
	style: VisioStyle,
	context: {
		interactive: boolean;
		static: boolean;
		warnings: Set<string>;
		defs: SVGDefsElement;
		resources: RenderResources;
		pageHeight: number;
	},
	world: VisioMatrix,
): DrawnGeometry {
	if (!pattern) return { paths: [base], outlines: [base], shadow: [base], line: [] };
	const { defs, resources, pageHeight } = context;
	const draw = (paints: readonly VisioPatternPaint[] = []) =>
		paints.map(({ path: d, style: own }) =>
			outlinePath(
				d,
				own,
				fillPaint(own, defs, resources, world, pageHeight),
				own.linePattern ? safeColor(own.lineColor) : 'none',
				context,
			),
		);
	const below = draw(pattern.fill),
		above = [...draw(pattern.line), ...draw(pattern.over)];
	const outlines = [base, ...above];
	if (pattern.fill) {
		const clip = svgElement('clipPath');
		clip.id = `visio-pattern-${++clipId}`;
		const edge = svgElement('path');
		edge.setAttribute('d', path);
		clip.append(edge);
		defs.append(clip);
		for (const node of below) node.setAttribute('clip-path', `url(#${clip.id})`);
		// Glow and reflection take the filled outline for the repeats.
		const whole = svgElement('path');
		whole.setAttribute('d', path);
		whole.setAttribute('fill', safeColor(style.fill, '#fff'));
		outlines.unshift(whole);
		base.setAttribute('fill', 'none');
	}
	if (pattern.line) base.setAttribute('stroke', 'none');
	// Unpainted parts still take the pointer.
	if (context.interactive && (pattern.fill || pattern.line))
		base.setAttribute('pointer-events', filled && style.fill !== 'none' ? 'all' : 'stroke');
	const paths = [...below, base, ...above];
	if (context.interactive) {
		const mark = svgElement('path');
		mark.dataset.geometry = 'mark';
		mark.setAttribute('d', base.getAttribute('d')!);
		mark.setAttribute('fill', 'none');
		mark.setAttribute('stroke-width', '0.025');
		mark.setAttribute('pointer-events', 'none');
		paths.push(mark);
	}
	return { paths, outlines, shadow: [base, ...above], line: above };
}
