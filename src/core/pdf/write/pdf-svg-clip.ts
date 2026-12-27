import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { isRectanglePath, parsePath, pathOperators, type PathSegment } from './pdf-path';
import { childElements } from './pdf-svg-dom';
import { basicShapePath } from './pdf-svg-shapes';
import { number, parseTransform, PdfFallback, urlId } from './pdf-svg-style';
import type { PdfVectorPage } from './pdf-vector';

/** How far one clip path may be cut by another in turn; a longer chain, or a cycle, is refused. */
const MAX_CLIP_DEPTH = 32;
/**
 * The clip segments one drawing may write. Every shape writes its clips in full, and a clip that is
 * cut by others brings theirs along, so a small file could ask for any amount.
 */
const MAX_CLIP_SEGMENTS = 1_000_000;

interface ClipPath {
	target: Element;
	shape: Element;
	/** The transforms of the clip path and of its shape, one after the other. */
	placed: AffineMatrix;
	segments: readonly PathSegment[];
	/** The sides of a rectangle, which is written as one while nothing moves it. */
	rect: readonly number[] | undefined;
	rule: 'W n' | 'W* n';
}
interface ClipStep {
	clip: ClipPath;
	matrix: AffineMatrix;
}

const still = (matrix: AffineMatrix) =>
	matrix.every((value, index) => value === IDENTITY_AFFINE[index]);

function moved(segments: readonly PathSegment[], matrix: AffineMatrix): readonly PathSegment[] {
	if (still(matrix)) return segments;
	const [a, b, c, d, e, f] = matrix;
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

/** Reads a clip path. Only one of a single shape is supported: a PDF clip has no union of outlines. */
function parseClip(target: Element): ClipPath | undefined {
	const [shape, extra] = childElements(target);
	if (
		target.localName !== 'clipPath' ||
		target.getAttribute('clipPathUnits') === 'objectBoundingBox' ||
		!shape ||
		extra
	)
		return undefined;
	const rect = shape.localName === 'rect';
	const d = rect ? basicShapePath(shape) : shape.localName === 'path' && shape.getAttribute('d');
	return {
		target,
		shape,
		placed: [target, shape]
			.flatMap((node) => parseTransform(node.getAttribute('transform')))
			.reduce<AffineMatrix>(composeAffine, IDENTITY_AFFINE),
		segments: parsePath(d || '') ?? [],
		rect: rect
			? ['x', 'y', 'width', 'height'].map((side) => number(shape.getAttribute(side)))
			: undefined,
		rule: !rect && shape.getAttribute('clip-rule') === 'evenodd' ? 'W* n' : 'W n',
	};
}

/** The clip paths of one drawing: each is read once, and all that is written is counted. */
export class SvgClips {
	readonly #read = new Map<Element, ClipPath | undefined>();
	constructor(
		/** What may still be written; drawings that share it are bounded together. */
		readonly work: { left: number } = { left: MAX_CLIP_SEGMENTS },
	) {}

	/**
	 * What `clip-path` of `element` clips to, in the element's own space, to be written with
	 * `writeSvgClips`. Clips on the clip path and on its shape cut it further: the first lies in the
	 * space the clip path is used in, the second in the shape's own.
	 */
	steps(
		element: Element,
		byId: (id: string) => Element | undefined,
		/** Whether outlines other than rectangles are allowed. */
		paths: boolean,
		matrix: AffineMatrix = IDENTITY_AFFINE,
		depth = 0,
	): ClipStep[] {
		const id = urlId(element.getAttribute('clip-path'));
		if (!id) return [];
		const target = byId(id);
		if (target && !this.#read.has(target)) this.#read.set(target, parseClip(target));
		const clip = target && this.#read.get(target);
		if (!clip || depth >= MAX_CLIP_DEPTH) throw new PdfFallback('clip path');
		const { segments } = clip;
		this.work.left -= 1 + segments.length;
		if (this.work.left < 0) throw new PdfFallback('too many clip path segments');
		const inner = composeAffine(matrix, clip.placed);
		if (
			!(clip.rect && still(inner)) &&
			(!segments.length || !(paths || isRectanglePath(moved(segments, inner))))
		)
			throw new PdfFallback('clip path');
		const steps: ClipStep[] = [];
		for (const [node, space] of [
			[clip.target, matrix],
			[clip.shape, inner],
		] as const)
			for (const step of this.steps(node, byId, paths, space, depth + 1)) steps.push(step);
		steps.push({ clip, matrix: inner });
		return steps;
	}
}

export function writeSvgClips(page: PdfVectorPage, steps: readonly ClipStep[]): void {
	for (const { clip, matrix } of steps) {
		if (clip.rect && still(matrix)) {
			const [x, y, width, height] = clip.rect;
			page.rect(x!, y!, width!, height!);
		} else for (const operator of pathOperators(moved(clip.segments, matrix))) page.op(operator);
		page.op(clip.rule);
	}
}
