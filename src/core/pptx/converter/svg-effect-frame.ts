// Its own module: only the effects need it, which are loaded on demand.
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { invertAffine, transformAffinePoint } from '../../geometry/affine-point';
import type { ShapeStyle } from '../core/types/shape-style';
import type { SvgBox } from './svg-ink-bounds';

/** The object an effect belongs to: its size, and how it lies on the slide. */
export interface EffectFrame {
	width: number;
	height: number;
	rotation?: number | undefined;
	flipHorizontal?: boolean | undefined;
	flipVertical?: boolean | undefined;
}

/** The stretch, skew, shift and fixed point of a shadow or a reflection (DrawingML units). */
export interface EffectPlacement {
	scaleX?: number | undefined;
	scaleY?: number | undefined;
	skewX?: number | undefined;
	skewY?: number | undefined;
	alignment?: ShapeStyle['shadowAlignment'];
	dx: number;
	dy: number;
}

const number = (value: number | undefined, fallback: number) =>
	value !== undefined && Number.isFinite(value) ? value : fallback;
/** The tangent of an angle in 60000ths of a degree; the format ends just before a right angle. */
const slope = (angle: number | undefined) =>
	Math.tan((Math.max(-89.9, Math.min(89.9, number(angle, 0) / 60_000)) * Math.PI) / 180);

export const isPlaced = ({ scaleX, scaleY, skewX, skewY }: Omit<EffectPlacement, 'dx' | 'dy'>) =>
	(scaleX ?? 100_000) !== 100_000 || (scaleY ?? 100_000) !== 100_000 || !!skewX || !!skewY;

/** From the object's own axes to the slide's, about the object's centre: its turn and flips. */
export function frameOnSlide(frame: EffectFrame): AffineMatrix {
	if (!frame.rotation && !frame.flipHorizontal && !frame.flipVertical) return IDENTITY_AFFINE;
	const angle = ((frame.rotation ?? 0) * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const [fx, fy] = [frame.flipHorizontal ? -1 : 1, frame.flipVertical ? -1 : 1];
	const [cx, cy] = [frame.width / 2, frame.height / 2];
	const [a, b, c, d] = [cos * fx, sin * fx, -sin * fy, cos * fy];
	return [a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy];
}

/**
 * Where a shadow or a reflection lies, on the axes `box` is measured on.
 *
 * Measured in PowerPoint: x' = sx * x + tan(kx) * y and y' = tan(ky) * x + sy * y about the point
 * of the painted box that `algn` names, and then the shift.
 */
export function placementMatrix(box: SvgBox, placement: EffectPlacement): AffineMatrix {
	const align = placement.alignment ?? 'b';
	const x =
		box.x + (/^(?:tl|l|bl)$/u.test(align) ? 0 : /^(?:tr|r|br)$/u.test(align) ? 1 : 0.5) * box.width;
	const y = box.y + (/^t/u.test(align) ? 0 : /^b/u.test(align) ? 1 : 0.5) * box.height;
	const a = number(placement.scaleX, 100_000) / 100_000;
	const b = slope(placement.skewY);
	const c = slope(placement.skewX);
	const d = number(placement.scaleY, 100_000) / 100_000;
	return [a, b, c, d, x - a * x - c * y + placement.dx, y - b * x - d * y + placement.dy];
}

/** `matrix`, which works on the slide's axes, on the object's own. */
export const onOwnAxes = (matrix: AffineMatrix, frame: AffineMatrix): AffineMatrix =>
	composeAffine(
		composeAffine(invertAffine(frame) ?? IDENTITY_AFFINE, matrix),
		frame,
	) as AffineMatrix;

export function boxThrough(box: SvgBox, matrix: AffineMatrix): SvgBox {
	const corners = [0, 1, 2, 3].map((corner) =>
		transformAffinePoint(
			matrix,
			box.x + (corner % 2) * box.width,
			box.y + (corner > 1 ? 1 : 0) * box.height,
		),
	);
	const [xs, ys] = [corners.map(({ x }) => x), corners.map(({ y }) => y)];
	const [x, y] = [Math.min(...xs), Math.min(...ys)];
	return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
}

export const grown = (box: SvgBox, by: number): SvgBox => ({
	x: box.x - by,
	y: box.y - by,
	width: box.width + 2 * by,
	height: box.height + 2 * by,
});

/** A matrix as an SVG transform; `undefined` when it changes nothing. */
export function transformValue(matrix: AffineMatrix): string | undefined {
	const [a, b, c, d, e, f] = matrix.map((part) => +part.toFixed(5) || 0);
	if (b || c) return `matrix(${[a, b, c, d, e, f].join(' ')})`;
	const parts = [
		e || f ? `translate(${e} ${f})` : '',
		a !== 1 || d !== 1 ? `scale(${a} ${d})` : '',
	];
	return parts.filter(Boolean).join(' ') || undefined;
}
