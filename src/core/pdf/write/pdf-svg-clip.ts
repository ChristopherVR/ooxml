import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { isRectanglePath, parsePath, pathOperators, type PathSegment } from './pdf-path';
import { childElements } from './pdf-svg-dom';
import { basicShapePath } from './pdf-svg-shapes';
import { number, parseTransform, PdfFallback, urlId } from './pdf-svg-style';
import type { PdfVectorPage } from './pdf-vector';

/** How far one clip path may be cut by another in turn; a longer chain, or a cycle, is refused. */
const MAX_CLIP_DEPTH = 32;

export interface SvgClipSource {
	byId(id: string): Element | undefined;
	/** Whether outlines other than rectangles are allowed. */
	paths(): boolean;
	/** Called for every clip path looked at, to bound the work of clips that many nodes share. */
	visit(): void;
}

function moved(segments: readonly PathSegment[], [a, b, c, d, e, f]: AffineMatrix): PathSegment[] {
	const x = (px: number, py: number) => a * px + c * py + e;
	const y = (px: number, py: number) => b * px + d * py + f;
	return segments.map((segment) => {
		if (segment.t === 'Z') return segment;
		const end = { x: x(segment.x, segment.y), y: y(segment.x, segment.y) };
		if (segment.t !== 'C') return { t: segment.t, ...end };
		const { x1, y1, x2, y2 } = segment;
		return { t: 'C', x1: x(x1, y1), y1: y(x1, y1), x2: x(x2, y2), y2: y(x2, y2), ...end };
	});
}

/**
 * The steps that clip a page to what `clip-path` of `element` names, in the element's own space.
 * Clips on the clip path and on its shape cut it further, each in the space of what carries it. Only
 * a clip path of one shape is supported: a PDF clip has no union of outlines.
 */
export function svgClipSteps(
	element: Element,
	source: SvgClipSource,
	matrix: AffineMatrix = IDENTITY_AFFINE,
	depth = 0,
): ((page: PdfVectorPage) => void)[] {
	const id = urlId(element.getAttribute('clip-path'));
	if (!id) return [];
	source.visit();
	const target = source.byId(id);
	const [shape, extra] = target ? childElements(target) : [];
	if (
		target?.localName !== 'clipPath' ||
		target.getAttribute('clipPathUnits') === 'objectBoundingBox' ||
		!shape ||
		extra ||
		depth >= MAX_CLIP_DEPTH
	)
		throw new PdfFallback('clip path');
	const space = (node: Element, outer: AffineMatrix) =>
		parseTransform(node.getAttribute('transform')).reduce<AffineMatrix>(composeAffine, outer);
	const outer = space(target, matrix);
	const inner = space(shape, outer);
	const steps = [
		...svgClipSteps(target, source, outer, depth + 1),
		...svgClipSteps(shape, source, inner, depth + 1),
	];
	const still = inner.every((value, index) => value === IDENTITY_AFFINE[index]);
	if (shape.localName === 'rect' && still) {
		const [x, y, width, height] = ['x', 'y', 'width', 'height'].map((side) =>
			number(shape.getAttribute(side)),
		);
		steps.push((page) => {
			page.rect(x!, y!, width!, height!);
			page.op('W n');
		});
		return steps;
	}
	const d =
		shape.localName === 'path'
			? shape.getAttribute('d')
			: shape.localName === 'rect' && basicShapePath(shape);
	const path = parsePath(d || '');
	const outline = path && !still ? moved(path, inner) : path;
	if (!outline?.length || (!source.paths() && !isRectanglePath(outline)))
		throw new PdfFallback('clip path');
	steps.push((page) => {
		for (const operator of pathOperators(outline)) page.op(operator);
		page.op(shape.getAttribute('clip-rule') === 'evenodd' ? 'W* n' : 'W n');
	});
	return steps;
}
