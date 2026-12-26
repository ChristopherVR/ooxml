/**
 * Bevel profiles, lighting and materials, DOM-free: the numbers the SVG bevel filter is built from.
 *
 * A bevel is drawn as a height field. Each of the 12 gallery bevels has a profile h(t): the surface
 * height at a fraction t of the bevel width from the outer edge (t = 0) to the face (t = 1). The
 * profiles are integrated from Visio 16 raster exports of a square with a 0.5 in bevel of each type:
 * the left and right edges give the sign of the slope, and the darker of the two its angle, on the
 * scale of the Circle bevel's known angles. The Angle bevel, not used for the scale, came out at
 * 1.02 instead of 1. Corners are rounded where Visio mitres them.
 *
 * `BevelLightingType` (1-15, 0 and anything above 15 read as 1) is the gallery's lighting. Each
 * entry holds the brightness of the face and of the four facets of the Angle bevel (a 45 degree
 * chamfer) relative to the unlit fill, measured from the same exports; `bevelLight` fits one
 * directional light and an ambient term to them. `BevelMaterialType` is read for the flat material
 * (7, no shading) and the three powder materials (9-11, which lighten the face and soften the
 * shading); the others, including the opaque white one (8), draw as the default material.
 * `BevelLightingAngle` turns the light clockwise (90 degrees moves a light from the top to the
 * right), but only with a `BevelLightingType` of 1-15; the light turns and flips with the shape.
 */
export interface BevelPoint {
	t: number;
	h: number;
}
/** Alternating t and h, in hundredths. */
const PROFILES: Record<number, readonly number[]> = {
	// Circle: a quarter circle, steep at the outer edge.
	1: [0, 0, 1, 14, 3, 24, 6, 34, 11, 46, 19, 59, 31, 72, 47, 85, 65, 94, 82, 98, 100, 100],
	// Relaxed Inset: a rounded rim, then a recess that slopes back down to the face.
	2: [
		0, 0, 2, 16, 5, 32, 9, 45, 15, 56, 21, 66, 28, 75, 47, 90, 51, 92, 68, 72, 79, 61, 89, 57, 100,
		55,
	],
	// Cross: two small steps up.
	3: [0, 0, 1, 4, 3, 7, 8, 10, 45, 12, 49, 16, 52, 26, 57, 30, 100, 30],
	// Cool Slant: a steep slant with a rounded shoulder.
	4: [0, 0, 2, 14, 9, 38, 28, 82, 36, 95, 45, 101, 53, 103, 100, 104],
	// Angle: a straight chamfer (45 degrees when the bevel is as high as it is wide).
	5: [0, 0, 100, 100],
	// Soft Round: a narrow rim, then a dish that sinks to the face.
	6: [0, 0, 4, 34, 6, 49, 10, 70, 14, 77, 20, 73, 40, 40, 55, 23, 67, 15, 77, 11, 100, 7],
	// Convex: a low sill, then a ramp that steepens towards the face.
	7: [0, 0, 2, 7, 21, 12, 33, 17, 46, 25, 59, 38, 72, 53, 82, 70, 90, 90, 92, 101, 100, 105],
	// Slope: a steep rim, a flat ridge and a steep drop to the face.
	8: [
		0, 0, 14, 81, 18, 94, 22, 99, 28, 102, 53, 103, 64, 100, 70, 92, 73, 82, 86, 6, 90, -1, 100, -6,
	],
	// Divot: a rounded edge and two hairline steps behind it.
	9: [
		0, 0, 1, 9, 3, 20, 7, 37, 10, 46, 20, 65, 29, 76, 42, 85, 55, 90, 57, 88, 84, 88, 86, 92, 100,
		93,
	],
	// Riblet: a rounded edge and a small step up near the face.
	10: [0, 0, 4, 20, 7, 29, 11, 38, 24, 57, 40, 74, 49, 82, 56, 86, 65, 88, 89, 88, 94, 96, 100, 97],
	// Hard Edge: a narrow, steep edge and a small step down.
	11: [0, 0, 4, 32, 17, 102, 19, 107, 25, 109, 62, 109, 66, 107, 71, 99, 78, 94, 100, 90],
	// Art Deco: two rounded steps.
	12: [
		0, 0, 1, 9, 3, 15, 10, 25, 22, 33, 33, 34, 35, 50, 39, 60, 45, 72, 53, 82, 64, 91, 76, 98, 88,
		102, 100, 103,
	],
};

/** The profile of a bevel type (1-12; others read as 5, a plain chamfer) as height points. */
export function bevelProfile(type: number): BevelPoint[] {
	const values = PROFILES[type] ?? PROFILES[5]!;
	return Array.from({ length: values.length / 2 }, (_, i) => ({
		t: values[2 * i]! / 100,
		h: values[2 * i + 1]! / 100,
	}));
}
/** Height of a profile at `t` in 0-1 (linear between points, clamped). */
export function bevelHeightAt(points: readonly BevelPoint[], t: number): number {
	if (t <= points[0]!.t) return points[0]!.h;
	for (let i = 1; i < points.length; i++) {
		const [a, b] = [points[i - 1]!, points[i]!];
		if (t <= b.t) return b.t === a.t ? b.h : a.h + ((b.h - a.h) * (t - a.t)) / (b.t - a.t);
	}
	return points[points.length - 1]!.h;
}

/** The inverse normal distribution for 0.5 < p < 1 (Winitzki's erf approximation, refined). */
function normalQuantile(p: number): number {
	const x = 2 * p - 1;
	const a = 0.147;
	const ln = Math.log(1 - x * x);
	const part = 2 / (Math.PI * a) + ln / 2;
	const erfInv = Math.sqrt(Math.sqrt(part * part - ln / a) - part);
	return Math.SQRT2 * erfInv;
}
/** The standard deviation of the blur the height field is read through, in bevel widths. */
export const BEVEL_BLUR_WIDTHS = 1 / 2.2;

export interface BevelHeightTable {
	/** Heights scaled to 0-1, for an `feComponentTransfer` table over the blurred alpha. */
	values: number[];
	/** Rise of the profile (highest minus lowest) in units of the bevel height. */
	rise: number;
}
/**
 * The table that turns a blurred alpha (an edge blurred with `BEVEL_BLUR_WIDTHS` bevel widths reads
 * Phi(d / sigma) at depth d) back into the bevel's height at that depth, so a height-field lighting
 * filter sees the profile instead of the blur's own S-curve. Depths beyond the bevel width are the
 * face. Alphas below one half are outside a straight edge but inside a corner: the profile runs on
 * there with the slope it starts with, so the corner is lit like its edges. `reach` is the part of
 * the bevel width that fits on the shape; the blur covers that part and the profile is cut there.
 */
export function bevelHeightTable(type: number, entries = 128, reach = 1): BevelHeightTable {
	const points = bevelProfile(type);
	const start = points[0]!.h;
	const slope = Math.max(-2, Math.min(2, (bevelHeightAt(points, 0.1) - start) / 0.1));
	const heights: number[] = [];
	for (let i = 0; i < entries; i++) {
		// A corner's tip reads one quarter; lower alphas are outside the shape.
		const alpha = Math.max(0.2, Math.min(i / (entries - 1), 0.9999));
		const depth =
			reach *
			BEVEL_BLUR_WIDTHS *
			(alpha < 0.5 ? -normalQuantile(1 - alpha) : normalQuantile(Math.max(alpha, 0.5001)));
		heights.push(depth < 0 ? start + slope * depth : bevelHeightAt(points, Math.min(reach, depth)));
	}
	const low = Math.min(...heights);
	const high = Math.max(...heights);
	const range = high - low || 1;
	return {
		values: heights.map((h) => Math.round(((h - low) / range) * 1e4) / 1e4),
		rise: range,
	};
}

/** Face, top, right, bottom, left brightness of the Angle bevel against the unlit fill. */
const LIGHTING_GAINS: Record<number, readonly [number, number, number, number, number]> = {
	1: [1.04, 1.09, 0.6, 0.51, 0.87],
	2: [0.96, 1.16, 0.69, 1.07, 0.98],
	3: [0.96, 1.09, 0.96, 0.7, 0.82],
	4: [0.84, 0.84, 0.28, 0.88, 1.55],
	5: [0.86, 0.95, 0.34, 0.8, 2.28],
	6: [1, 1, 2.28, 1, 2.28],
	7: [0.85, 0.37, 1.12, 1.21, 1.46],
	8: [0.79, 0.38, 0.87, 1.1, 1.34],
	9: [0.7, 0.38, 0.53, 0.89, 0.96],
	10: [0.99, 0.64, 0.55, 1.26, 1.39],
	11: [0.75, 0.38, 1.53, 1.01, 1.25],
	12: [1, 1.29, 1.01, 1, 1],
	13: [0.98, 0.66, 0.58, 1.0, 0.96],
	14: [1, 1, 1.59, 1, 2.28],
	15: [1, 1.14, 1.5, 1.14, 1.85],
};
export const BEVEL_LIGHTING_TYPES = Object.keys(LIGHTING_GAINS).length;
/** A lighting gallery type; 0 (the default) and out-of-range values are the first, three point. */
export const normalBevelLighting = (type: number): number =>
	Number.isInteger(type) && type >= 1 && type <= BEVEL_LIGHTING_TYPES ? type : 1;

export interface BevelLight {
	/** Direction to the light on the page (degrees clockwise from the right, y down). */
	azimuth: number;
	/** Height of the light above the page plane in degrees. */
	elevation: number;
	/** Brightness of a surface facing the light head on, against the unlit fill. */
	diffuse: number;
	/** Brightness of a surface the light does not reach. */
	ambient: number;
	/** Brightness of the flat face. */
	face: number;
}
const FACET = Math.SQRT1_2;
/**
 * One directional light and an ambient term fitted to the measured facet brightness of the Angle
 * bevel: brightness = ambient + diffuse * (n . L), with the facet normals tilted 45 degrees.
 */
export function bevelLight(lighting: number): BevelLight {
	const [face, top, right, bottom, left] = LIGHTING_GAINS[normalBevelLighting(lighting)]!;
	const lx = (right - left) / (2 * FACET);
	const ly = (bottom - top) / (2 * FACET);
	const lz = (face - (top + right + bottom + left) / 4) / (1 - FACET);
	const diffuse = Math.hypot(lx, ly, lz) || 1;
	return {
		azimuth: (Math.atan2(ly, lx) * 180) / Math.PI,
		elevation: (Math.asin(Math.max(-1, Math.min(1, lz / diffuse))) * 180) / Math.PI,
		diffuse,
		ambient: face - lz,
		face,
	};
}

export interface BevelMaterial {
	/** Multiplier of the shading's departure from the face. */
	contrast: number;
	/** Fraction of white mixed into the face (the powder materials). */
	lift: number;
}
/** Material 7 is flat (no shading) and 9-11 are the powder materials; every other value is plain. */
export function bevelMaterial(type: number): BevelMaterial {
	switch (type) {
		case 7:
			return { contrast: 0, lift: 0 };
		case 9:
			return { contrast: 0.7, lift: 0.2 };
		case 10:
			return { contrast: 0.45, lift: 0.5 };
		case 11:
			return { contrast: 0.45, lift: 0.8 };
		default:
			return { contrast: 1, lift: 0 };
	}
}
/** Materials the renderer cannot draw (8 is an opaque white one) and that draw as the default. */
export const isUndrawnBevelMaterial = (type: number): boolean => type === 8;
