/**
 * The cross sections of Visio's twelve top bevels, measured on its raster export: the outline of a
 * box turned by 90 degrees is the bevel itself, and what lies behind its rim follows from the light
 * on it, which is known from domes (`light-rigs.ts`). Alternately how far a point is from the edge
 * and how high it is, in thousandths of the width and height of the bevel. Every one is as high as
 * the bevel at its highest, which lies in the plane of the shape.
 */
const PROFILES: readonly (readonly number[])[] = [
	// Circle.
	[
		0, 0, 9, 131, 34, 259, 76, 383, 134, 500, 207, 609, 293, 707, 391, 793, 500, 866, 617, 924, 741,
		966, 869, 991, 1000, 1000,
	],
	// Relaxed Inset.
	[
		0, 0, 7, 143, 27, 294, 59, 424, 82, 497, 118, 586, 181, 703, 220, 760, 264, 815, 329, 880, 363,
		909, 441, 964, 501, 995, 507, 993, 668, 803, 723, 746, 772, 703, 827, 670, 868, 652, 928, 640,
		1000, 635,
	],
	// Cross.
	[
		0, 0, 7, 34, 25, 65, 46, 83, 77, 96, 418, 96, 421, 102, 436, 104, 460, 117, 486, 146, 499, 185,
		501, 914, 509, 943, 522, 964, 548, 987, 582, 1000, 1000, 1000,
	],
	// Cool Slant.
	[
		0, 0, 4, 96, 12, 143, 27, 203, 64, 307, 152, 518, 254, 740, 296, 823, 324, 867, 355, 906, 392,
		940, 439, 971, 483, 990, 517, 997, 548, 997, 551, 1000, 1000, 1000,
	],
	// Angle.
	[0, 0, 1000, 1000],
	// Soft Round.
	[
		0, 0, 9, 250, 17, 370, 46, 617, 66, 745, 92, 865, 116, 943, 132, 979, 145, 997, 168, 994, 194,
		973, 225, 926, 345, 716, 392, 644, 465, 556, 514, 506, 556, 470, 603, 437, 647, 410, 697, 386,
		751, 364, 874, 335, 939, 328, 1000, 325,
	],
	// Convex.
	[
		0, 0, 7, 47, 20, 70, 38, 86, 69, 96, 145, 96, 147, 102, 189, 107, 238, 120, 311, 148, 366, 177,
		431, 219, 522, 292, 564, 331, 652, 424, 704, 490, 762, 570, 824, 674, 863, 755, 884, 810, 902,
		891, 905, 938, 918, 969, 947, 992, 975, 1000, 1000, 1000,
	],
	// Slope.
	[
		0, 0, 7, 130, 17, 208, 124, 747, 145, 833, 165, 891, 181, 922, 199, 948, 223, 971, 236, 979,
		257, 990, 288, 997, 566, 995, 621, 982, 663, 953, 686, 919, 704, 885, 736, 793, 871, 132, 882,
		93, 902, 55, 931, 27, 962, 13, 1000, 9,
	],
	// Divot: how deep its moat is follows from the highlights of boxes turned by 15 to 45 degrees.
	[
		0, 0, 4, 78, 14, 164, 30, 245, 69, 388, 95, 464, 139, 568, 191, 667, 249, 747, 316, 815, 374,
		859, 408, 880, 475, 911, 530, 927, 536, 922, 539, 905, 540, 650, 541, 593, 544, 551, 548, 520,
		551, 505, 555, 500, 842, 500, 846, 505, 850, 520, 853, 551, 856, 593, 857, 650, 859, 940, 863,
		956, 876, 977, 902, 990, 928, 997, 1000, 1000,
	],
	// Riblet.
	[
		0, 0, 7, 96, 22, 177, 46, 255, 87, 357, 145, 464, 189, 531, 259, 625, 332, 708, 454, 828, 499,
		862, 546, 888, 603, 906, 632, 911, 663, 911, 665, 914, 889, 914, 913, 930, 928, 974, 944, 992,
		962, 1000, 1000, 1000,
	],
	// Hard Edge.
	[
		0, 0, 9, 117, 38, 289, 168, 945, 178, 977, 194, 992, 204, 997, 611, 997, 637, 994, 650, 986,
		676, 940, 702, 911, 733, 887, 783, 859, 827, 842, 884, 828, 941, 820, 1000, 818,
	],
	// Art Deco.
	[
		0, 0, 7, 68, 17, 107, 35, 151, 72, 208, 113, 253, 155, 284, 217, 315, 275, 331, 335, 333, 337,
		406, 345, 461, 363, 534, 384, 591, 418, 661, 447, 708, 483, 758, 530, 810, 579, 854, 621, 885,
		684, 924, 689, 924, 743, 953, 793, 969, 801, 974, 874, 992, 908, 995, 926, 1000, 1000, 1000,
	],
];
/** How finely a profile is looked up. */
export const PROFILE_STEPS = 1024;
/** Two pieces that meet at less than this are one curved surface; else there is an edge. */
const CREASE = (35 * Math.PI) / 180;
/** A piece this many times as long as its neighbour is straight, and the curve runs into it. */
const STRAIGHT = 3;
/** The steepest a surface gets. */
const UPRIGHT = 1.5705;

export interface BevelSurface {
	/** Corners of the cross section: `t` from the edge inwards, `h` upwards, both 0 to 1. */
	points: readonly { t: number; h: number }[];
	/** The slope of the surface at both ends of each piece between two of them. */
	pieces: readonly (readonly [number, number])[];
	/** Of the bevel at `PROFILE_STEPS + 1` places: how high it is, and the slope of its surface. */
	heights: Float32Array;
	slopes: Float32Array;
}
const surfaces = new Map<number, BevelSurface>();

/** The cross section of a bevel type (1 to 12), with the slopes of a smooth surface where it is one. */
export function bevelSurface(type: number): BevelSurface {
	const known = surfaces.get(type);
	if (known) return known;
	const values = PROFILES[type - 1] ?? PROFILES[4]!;
	const points = Array.from({ length: values.length / 2 }, (_, i) => ({
		t: values[2 * i]! / 1000,
		h: values[2 * i + 1]! / 1000,
	}));
	const [angles, lengths] = [Math.atan2, Math.hypot].map((of) =>
		points.slice(1).map((b, i) => of(b.h - points[i]!.h, b.t - points[i]!.t)),
	) as [number[], number[]];
	/** The slope of the surface at a corner, seen from one of the pieces that meet there. */
	const at = (corner: number, piece: number): number => {
		const next = corner === piece ? piece - 1 : corner;
		const [own, other] = [angles[piece]!, angles[next]];
		let slope = own;
		if (other !== undefined && Math.abs(own - other) <= CREASE) {
			const longer = lengths[piece]! / lengths[next]!;
			slope = longer >= STRAIGHT ? own : longer <= 1 / STRAIGHT ? other : (own + other) / 2;
		}
		return Math.tan(Math.max(-UPRIGHT, Math.min(UPRIGHT, slope)));
	};
	const pieces = angles.map((_, piece) => [at(piece, piece), at(piece + 1, piece)] as const);
	const heights = new Float32Array(PROFILE_STEPS + 1);
	const slopes = new Float32Array(PROFILE_STEPS + 1);
	let piece = 0;
	for (let step = 0; step <= PROFILE_STEPS; step++) {
		const t = step / PROFILE_STEPS;
		while (piece < pieces.length - 1 && points[piece + 1]!.t < t) piece++;
		const [a, b] = [points[piece]!, points[piece + 1]!];
		const share = b.t > a.t ? Math.max(0, Math.min(1, (t - a.t) / (b.t - a.t))) : 1;
		heights[step] = a.h + (b.h - a.h) * share;
		slopes[step] = between(pieces[piece]!, share);
	}
	const surface = { points, pieces, heights, slopes };
	surfaces.set(type, surface);
	return surface;
}
/** The slope at a share of the way along a piece: its angle changes evenly. */
export const between = ([from, to]: readonly [number, number], share: number): number =>
	from === to ? from : Math.tan(Math.atan(from) + (Math.atan(to) - Math.atan(from)) * share);
