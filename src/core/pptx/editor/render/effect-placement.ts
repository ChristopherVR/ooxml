/**
 * Where a shadow or a reflection lies: the one rule for the editors and the exports.
 */
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../../geometry/affine';
import { invertAffine, transformAffinePoint } from '../../../geometry/affine-point';
import type { ShapeStyle } from '../../core/types/shape-style';
import type { TextStyle } from '../../core/types/text';

export interface EffectBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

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

/** The point of a box that `algn` names, as shares of its width and height. */
const fixedPoint = ({ alignment = 'b' }: Pick<EffectPlacement, 'alignment'>): [number, number] => [
	/^(?:tl|l|bl)$/u.test(alignment) ? 0 : /^(?:tr|r|br)$/u.test(alignment) ? 1 : 0.5,
	/^t/u.test(alignment) ? 0 : /^b/u.test(alignment) ? 1 : 0.5,
];

/**
 * Where a shadow or a reflection lies, on the axes `box` is measured on.
 *
 * Measured in PowerPoint: x' = sx * x + tan(kx) * y and y' = tan(ky) * x + sy * y about the point
 * of the painted box that `algn` names, and then the shift.
 */
export function placementMatrix(box: EffectBox, placement: EffectPlacement): AffineMatrix {
	const [across, down] = fixedPoint(placement);
	const [x, y] = [box.x + across * box.width, box.y + down * box.height];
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

export function boxThrough(box: EffectBox, matrix: AffineMatrix): EffectBox {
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

const radians = (degrees: number | undefined, fallback: number) =>
	(number(degrees, fallback) * Math.PI) / 180;

/**
 * The placement and the fade direction (radians) of an `a:reflection` (ECMA-376 20.1.8.50).
 *
 * What it leaves out has the default of the format, as measured in PowerPoint: without `sy` it is
 * not mirrored (100 %), without `dir` it moves to the right, and without `algn` its fixed point is
 * the middle of the lower edge. PowerPoint ignores `rot`, which the format does not have.
 */
export function reflectionPlacement(style: ShapeStyle): { place: EffectPlacement; fade: number } {
	const direction = radians(style.reflectionDirection, 0);
	const distance = Math.max(0, number(style.reflectionDistance, 0));
	return {
		place: {
			scaleX: style.reflectionScaleX,
			scaleY: style.reflectionScaleY,
			skewX: style.reflectionSkewX,
			skewY: style.reflectionSkewY,
			alignment: style.reflectionAlignment,
			dx: +(Math.cos(direction) * distance).toFixed(3),
			dy: +(Math.sin(direction) * distance).toFixed(3),
		},
		fade: radians(style.reflectionFadeDirection, 90),
	};
}

/**
 * The reflection of a run of text as that of an object. PowerPoint makes its `dist` grow with the
 * font size (measured from 12 to 72 pt with distances of 3, 6 and 15 pt); `size` is in pixels.
 */
export const textReflectionStyle = (
	style: TextStyle | undefined,
	size: number,
): ShapeStyle | undefined =>
	style?.textReflection
		? {
				reflectionStartOpacity: style.textReflectionStartOpacity ?? 1,
				reflectionEndOpacity: style.textReflectionEndOpacity,
				reflectionEndPosition: style.textReflectionEndPosition,
				reflectionBlurRadius: style.textReflectionBlur,
				reflectionDistance: number(style.textReflectionOffset, 0) * size * 0.0492,
				reflectionDirection: style.textReflectionDirection,
				reflectionFadeDirection: style.textReflectionFadeDirection,
				reflectionScaleX: style.textReflectionScaleX,
				reflectionScaleY: style.textReflectionScaleY,
				reflectionSkewX: style.textReflectionSkewX,
				reflectionSkewY: style.textReflectionSkewY,
				reflectionAlignment: style.textReflectionAlignment,
			}
		: undefined;

/**
 * The part of a line that a reflection of text mirrors, above the baseline, as a share of the font
 * size. The mirror is the baseline, and what hangs below it is mirrored to above it.
 */
export const TEXT_REFLECTION_BAND = 0.94;

/** Where the baseline of a run lies in its box, whose line is 1.2 times the font size high. */
const BASELINE = 0.79;

/** A reflection as the transform and the mask of a copy that lies on its object. */
export interface ReflectionCss {
	transform: string;
	transformOrigin: string;
	maskImage: string;
	filter?: string;
}

/**
 * {@link reflectionPlacement} for CSS. `frame` is the object, which a reflection with
 * `rotWithShape="0"` does not turn with; without one it is a run of text.
 *
 * The fade runs from corner to corner of the reflection's box. The mask lies on the copy, which the
 * transform moves with it, so its direction is the one that the transform turns into the fade's.
 */
export function reflectionCss(style: ShapeStyle, frame?: EffectFrame): ReflectionCss {
	const { place, fade } = reflectionPlacement(style);
	const bottom = frame ? 1 : BASELINE;
	const turn =
		frame && style.reflectionRotateWithShape === false ? frameOnSlide(frame) : IDENTITY_AFFINE;
	const turned = turn !== IDENTITY_AFFINE;
	const { width, height } = turned && frame ? frame : { width: 0, height: 0 };
	const matrix = onOwnAxes(
		placementMatrix(boxThrough({ x: 0, y: 0, width, height }, turn), place),
		turn,
	);
	const [a, b, c, d] = composeAffine(turn, matrix);
	const [x, y] = [Math.cos(fade), Math.sin(fade)];
	const angle = Math.atan2(a * x + b * y, -(c * x + d * y));
	const up = Math.cos(angle) * (1 - bottom);
	const share = (value: number | undefined, fallback: number) =>
		Math.min(1, Math.max(0, number(value, fallback)));
	const stop = (opacity: number, at: number) =>
		`rgba(0,0,0,${opacity}) ${+((Math.max(0, up) + (1 - Math.abs(up)) * at) * 100).toFixed(2)}%`;
	const start = share(style.reflectionStartPosition, 0);
	const opaque = share(style.reflectionStartOpacity, 1);
	const [across, down] = fixedPoint(place);
	const blur = number(style.reflectionBlurRadius, 0) / 2;
	return {
		transform: `matrix(${matrix.map((part) => +part.toFixed(4) || 0).join(', ')})`,
		transformOrigin: turned ? '0 0' : `${across * 100}% ${down * bottom * 100}%`,
		maskImage: `linear-gradient(${[
			`${+((angle * 180) / Math.PI).toFixed(2) || 0}deg`,
			...(start > 0 ? [stop(opaque, 0)] : []),
			stop(opaque, start),
			stop(
				share(style.reflectionEndOpacity, 0),
				Math.max(start, share(style.reflectionEndPosition, 1)),
			),
		].join(', ')})`,
		...(blur > 0 && { filter: `blur(${+blur.toFixed(2)}px)` }),
	};
}

/**
 * Whether there is a reflection: a file can write one with no more than its scale, and one that was
 * switched off has a start opacity of 0.
 */
export const hasReflection = (style: ShapeStyle): boolean =>
	style.reflectionStartOpacity === undefined
		? [
				style.reflectionScaleY,
				style.reflectionDistance,
				style.reflectionBlurRadius,
				style.reflectionEndPosition,
				style.reflectionAlignment,
			].some(Boolean)
		: style.reflectionStartOpacity > 0;
