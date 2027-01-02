/**
 * The colour operations of an effect DAG as `feColorMatrix` values: rows of R, G, B, A and a
 * constant for each channel of the result, on 0..1 channels.
 */
export type Matrix = number[];
export type Rgb = [number, number, number];

/** Turns a small difference into a hard edge, for thresholds. */
export const STEEP = 1000;
/** Rec. 709 weights, as in the painters' other grayscale filters. */
const [LR, LG, LB] = [0.2126, 0.7152, 0.0722];

const alphaRow = (slope: number, offset = 0) => [0, 0, 0, slope, offset];
/** Each channel scaled by `slope` and moved by `offset`. */
export const channels = (slope: number, offset = 0): Matrix => [
	...[slope, 0, 0, 0, offset],
	...[0, slope, 0, 0, offset],
	...[0, 0, slope, 0, offset],
	...alphaRow(1),
];
export const alphaOnly = (slope: number, offset = 0): Matrix => [
	...channels(1).slice(0, 15),
	...alphaRow(slope, offset),
];
/** One colour in the alpha of the input. */
export const inColor = ([r, g, b]: Rgb, slope: number, offset = 0): Matrix => [
	...[0, 0, 0, 0, r],
	...[0, 0, 0, 0, g],
	...[0, 0, 0, 0, b],
	...alphaRow(slope, offset),
];
/** A ramp from `from` (dark) to `to` (light) over the luminance. */
export const ramp = (from: Rgb, to: Rgb): Matrix => [
	...from.flatMap((dark, channel) => {
		const span = (to[channel] ?? 0) - dark;
		return [LR * span, LG * span, LB * span, 0, dark];
	}),
	...alphaRow(1),
];
export const UNCHANGED = String(channels(1));
export const saturation = (s: number): Matrix => [
	...[LR + (1 - LR) * s, LG - LG * s, LB - LB * s, 0, 0],
	...[LR - LR * s, LG + (1 - LG) * s, LB - LB * s, 0, 0],
	...[LR - LR * s, LG - LG * s, LB + (1 - LB) * s, 0, 0],
	...alphaRow(1),
];
/** The `hueRotate` matrix of the Filter Effects specification. */
export const hueTurn = (degrees: number): Matrix => {
	const angle = (degrees * Math.PI) / 180;
	const [c, s] = [Math.cos(angle), Math.sin(angle)];
	return [
		...[
			0.213 + c * 0.787 - s * 0.213,
			0.715 - c * 0.715 - s * 0.715,
			0.072 - c * 0.072 + s * 0.928,
		],
		...[0, 0],
		...[0.213 - c * 0.213 + s * 0.143, 0.715 + c * 0.285 + s * 0.14, 0.072 - c * 0.072 - s * 0.283],
		...[0, 0],
		...[
			0.213 - c * 0.213 - s * 0.787,
			0.715 - c * 0.715 + s * 0.715,
			0.072 + c * 0.928 + s * 0.072,
		],
		...[0, 0],
		...alphaRow(1),
	];
};
/** The `sepia()` matrix of the same specification. */
export const sepia = (amount: number): Matrix => {
	const k = 1 - Math.min(1, Math.max(0, amount));
	return [
		...[0.393 + 0.607 * k, 0.769 - 0.769 * k, 0.189 - 0.189 * k, 0, 0],
		...[0.349 - 0.349 * k, 0.686 + 0.314 * k, 0.168 - 0.168 * k, 0, 0],
		...[0.272 - 0.272 * k, 0.534 - 0.534 * k, 0.131 + 0.869 * k, 0, 0],
		...alphaRow(1),
	];
};

export const rgbOf = (color: string | undefined): Rgb | undefined => {
	const match = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/iu.exec(color ?? '');
	return match
		? ([1, 2, 3].map((group) => Number.parseInt(match[group] ?? '0', 16) / 255) as Rgb)
		: undefined;
};

/** White from the luminance `threshold` up, black below it. */
export const blackOrWhite = (threshold: number): Matrix => [
	...[0, 1, 2].flatMap(() => [
		...[LR, LG, LB].map((weight) => weight * STEEP),
		...[0, 1 - STEEP * threshold],
	]),
	...alphaRow(1),
];
