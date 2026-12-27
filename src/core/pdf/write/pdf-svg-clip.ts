import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { isRectanglePath, parsePath, pathOperators, type PathSegment } from './pdf-path';
import { transformed } from './pdf-raster';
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
	/** The clip path and its shape, each of which may be cut by others. */
	target: Element;
	shape: Element;
	/** The transforms of the two, one after the other. */
	placed: AffineMatrix;
	segments: PathSegment[];
	rule: 'W n' | 'W* n';
}
type ClipStep = readonly [clip: ClipPath, matrix: AffineMatrix];

/** A rectangle that nothing moves is written as one. */
const upright = ({ shape }: ClipPath, matrix: AffineMatrix) =>
	shape.localName === 'rect' && still(matrix);
const still = (matrix: AffineMatrix) => matrix.join() === IDENTITY_AFFINE.join();
const POINTS = [
	['x', 'y'],
	['x1', 'y1'],
	['x2', 'y2'],
] as const;

function moved({ segments }: ClipPath, matrix: AffineMatrix): readonly PathSegment[] {
	if (still(matrix)) return segments;
	return segments.map((segment) => {
		const to = { ...segment } as unknown as Record<string, number>;
		for (const [x, y] of POINTS)
			if (x in to) [to[x], to[y]] = transformed(matrix, to[x]!, to[y]!) as [number, number];
		return to as unknown as PathSegment;
	});
}

/** Reads a clip path. Only one of a single shape is supported: a PDF clip has no union of outlines. */
export function readClip(target: Element | undefined): ClipPath | undefined {
	const [shape, extra] = target ? childElements(target) : [];
	if (
		!shape ||
		extra ||
		target!.localName !== 'clipPath' ||
		target!.getAttribute('clipPathUnits') === 'objectBoundingBox'
	)
		return undefined;
	const d = shape.localName === 'path' ? shape.getAttribute('d') : basicShapePath(shape);
	return {
		target: target!,
		shape,
		placed: [target!, shape]
			.flatMap((node) => parseTransform(node.getAttribute('transform')))
			.reduce<AffineMatrix>(composeAffine, IDENTITY_AFFINE),
		segments: parsePath(d || '') ?? [],
		rule: shape.getAttribute('clip-rule') === 'evenodd' ? 'W* n' : 'W n',
	};
}

/** The clip paths of one drawing: each is read once, and all that is written is counted. */
export class SvgClips {
	readonly #read = new Map<Element | undefined, ClipPath | undefined>();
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
		if (!this.#read.has(target)) this.#read.set(target, readClip(target));
		const clip = this.#read.get(target);
		if (!clip || depth >= MAX_CLIP_DEPTH) throw new PdfFallback('clip path');
		const { length } = clip.segments;
		if ((this.work.left -= 1 + length) < 0) throw new PdfFallback('too many clip path segments');
		const inner = composeAffine(matrix, clip.placed);
		if (!upright(clip, inner) && !(length && (paths || isRectanglePath(moved(clip, inner)))))
			throw new PdfFallback('clip path');
		return [
			...this.steps(clip.target, byId, paths, matrix, depth + 1),
			...this.steps(clip.shape, byId, paths, inner, depth + 1),
			[clip, inner],
		];
	}
}

export function writeSvgClips(page: PdfVectorPage, steps: readonly ClipStep[]): void {
	for (const [clip, matrix] of steps) {
		if (upright(clip, matrix)) {
			const side = (name: string) => number(clip.shape.getAttribute(name));
			page.rect(side('x'), side('y'), side('width'), side('height'));
		} else for (const operator of pathOperators(moved(clip, matrix))) page.op(operator);
		page.op(clip.rule);
	}
}
