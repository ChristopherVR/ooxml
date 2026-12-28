import { invertAffine } from '../geometry/affine-point';
import type { VisioMatrix, VisioPatternPaint } from './model';
import { planeMatrix, type SolidRender } from './scene-3d';
import { projectPathData, type Projection } from './solid-3d';
import { visioPathBox } from './ui/path-box';

/** The most characters of clips that the repeats of one fill may have of their own. */
const MAX_CLIPS = 500_000;

/** Where a paint of a pattern lies on a shape in 3-D: its moved outline, or a matrix for all of it. */
export interface LaidPaint {
	path?: string;
	matrix?: VisioMatrix;
	/** What to clip it to, under its own matrix. */
	clip: string;
}

/**
 * Lays the paints of a pattern on a shape in 3-D. A perspective moves each point of a plain outline; a
 * gradient, a hatch or a picture, of which each repeat has its own, takes the matrix that is right at
 * its middle. `drawn` are the outlines as they are drawn, and `clipped` is all that the shape fills.
 */
export function layPattern(
	paints: readonly VisioPatternPaint[],
	drawn: readonly string[],
	{ projection }: SolidRender,
	clipped = '',
): LaidPaint[] {
	const shown = projectPathData(clipped, projection) || clipped;
	const { perspective } = projection;
	const each = perspective && shown.length * paints.length < MAX_CLIPS;
	return paints.map(({ style, path }, index) => {
		const flat = perspective && !style.fillGradient && !style.fillPattern;
		const moved = flat && projectPathData(drawn[index]!, projection);
		if (moved) return { path: moved, clip: shown };
		const box = perspective ? visioPathBox(path, [1, 0, 0, 1, 0, 0]) : undefined;
		const [left, bottom, right, top] = box ?? [0, 0, 0, 0];
		const matrix = planeMatrix({ width: left + right, height: bottom + top }, { projection });
		// The matrix moves the clip as well, and with a perspective only roughly to its place.
		const back = each && clipped ? invertAffine(matrix) : undefined;
		if (!back) return { matrix, clip: clipped };
		const point: Projection['point'] = (...at) => {
			const { x, y } = projection.point(...at);
			return {
				x: back[0] * x + back[2] * y + back[4],
				y: back[1] * x + back[3] * y + back[5],
			};
		};
		return { matrix, clip: projectPathData(clipped, { ...projection, point }) ?? clipped };
	});
}
