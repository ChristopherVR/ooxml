/**
 * The light of Visio's 3-D shapes. Every `BevelLightingType` was measured on pictures of domes,
 * cylinders and backs turned to all sides in a grey and in black, which show each direction a
 * surface can have, and on 289 black squares turned in steps of 8 degrees, which show reflections
 * alone. An even light and two to five lamps give the squares within one level of 255 and the domes
 * within 1 to 4 on average: a lamp lights a surface by the cosine to it, and is mirrored by it as in
 * Phong's model. Lamps turn and flip with the shape, the viewer does not. These numbers are a fit;
 * what Visio itself starts from is not known.
 */
import type { Lamps } from '../scene-3d';
import type { VisioBevel } from '../bevel-3d';

/** Direction to the lamp (y up, z to the viewer), then its light and its reflection, each grey or RGB. */
type Lamp = readonly number[];
/** The even light, grey or RGB, and the lamps of the lighting types 1 to 15. */
const RIGS: readonly (readonly Lamp[])[] = [
	[
		[0],
		[-0.269, 0.651, 0.71, 1.13, 1.13],
		[0.248, -0.849, 0.466, 0.508, 0.489],
		[-0.291, -0.556, -0.778, 0.978, 0.948],
	],
	[
		[0.118],
		[-0.409, -0.527, 0.745, 1.06, 1.04],
		[0.349, 0.936, 0.053, 1.02, 0.876],
		[0.753, -0.094, -0.652, 0.524, 0.369],
	],
	[
		[0.465],
		[0.996, -0.011, 0.089, 0.254, 0],
		[-0.157, 0.265, 0.951, 0.39, 0],
		[-0.003, 0.996, -0.089, 0.213, 0],
		[0.249, 0.689, 0.681, 0.135, 0.791],
	],
	[[0.277], [-0.734, 0.592, 0.332, 0.883, 0.841], [-0.675, -0.67, 0.309, 0.897, 0.869]],
	[
		[0.125],
		[-0.764, -0.569, 0.303, 1.14, 1.08],
		[0.14, 0.897, 0.418, 0.554, 0.538],
		[-0.954, 0.248, 0.168, 1.08, 0.915],
	],
	[[0.998], [1, -0.001, 0.008, 0, 0.856], [-1, 0.002, 0.013, 0, 0.893]],
	[
		[0, 0, 0],
		[-0.731, -0.655, 0.189, 0.632, 0.605, 0.555, 0.597, 0.575, 0.524],
		[-0.486, 0.25, 0.837, 0.439, 0.437, 0.368, 0, 0, 0],
		[-0.622, -0.67, 0.406, 0.917, 0.884, 0.853, 0, 0, 0],
		[0.97, 0.187, -0.153, 0.899, 0.838, 0.719, 0.709, 0.66, 0.567],
	],
	[
		[0, 0, 0],
		[-0.452, 0.277, 0.848, 0.436, 0.437, 0.355, 0, 0, 0],
		[-0.731, -0.654, 0.192, 0.69, 0.65, 0.546, 0.593, 0.556, 0.45],
		[-0.619, -0.667, 0.415, 0.802, 0.689, 0.618, 0, 0, 0],
		[0.968, 0.183, -0.17, 1.47, 1.28, 0.967, 0, 0, 0],
	],
	[
		[0, 0, 0],
		[0.888, 0.43, -0.164, 0.736, 0.67, 0.386, 0, 0, 0],
		[-0.352, -0.113, 0.929, 0.44, 0.436, 0.321, 0, 0, 0],
		[-0.62, -0.666, 0.416, 0.765, 0.601, 0.498, 0, 0, 0],
		[-0.731, -0.655, 0.191, 0.681, 0.171, 0.166, 0.597, 0.142, 0.142],
	],
	[
		[0.115, 0.114, 0.115],
		[-0.147, 0.361, 0.921, 0.436, 0.437, 0.437, 0, 0, 0],
		[-0.61, -0.671, 0.421, 0.989, 0.97, 1.1, 0, 0, 0],
		[-0.729, -0.655, 0.199, 0.349, 0.37, 0.365, 0.263, 0.271, 0.271],
		[0.8, 0.579, -0.16, 0.402, 0.443, 0.472, 0.323, 0.356, 0.38],
	],
	[
		[0, 0, 0.0186],
		[0.97, 0.191, -0.153, 0.962, 1.18, 1.34, 0.766, 0.945, 1.09],
		[-0.504, 0.252, 0.826, 0.35, 0.438, 0.432, 0, 0, 0],
		[-0.732, -0.653, 0.194, 0.461, 0.491, 0.58, 0.449, 0.482, 0.583],
		[-0.628, -0.664, 0.406, 0.699, 0.689, 0.961, 0, 0, 0],
	],
	[
		[0.994, 0.994, 0.993],
		[-0.165, 0.951, 0.262, 0, 0, 0, 0.745, 0.745, 0.745],
		[0.87, 0, -0.493, 0.0339, 0.0359, 0.039, 1.91, 2.3, 2.54],
		[-0.729, -0.659, 0.187, 0.0254, 0.0263, 0.0266, 3.54, 3.54, 3.54],
	],
	[[0.254], [-0.409, -0.526, 0.746, 0.833, 0.827], [0.237, 0.899, 0.369, 0.296, 0.292]],
	[[0.989], [-1, 0.013, 0.012, 1.02, 0.912], [1, 0.011, 0.005, 0.708, 0.604]],
	[
		[1.04],
		[-1, 0.009, -0.004, 1.1, 0],
		[0.019, -0.924, -0.383, 0.395, 0],
		[0.988, 0.043, -0.149, 0.783, 0],
		[-0.057, 0.871, -0.488, 0.381, 0],
		[-0.188, -0.822, 0.537, 0, 0.993],
	],
];

/**
 * Diffuse light on the flat front and back, in 128ths. The same levels hold on pictures and
 * solid fills as they turn. Visio 16, measured on grey ramps (`picture-light-native.md`).
 * The lamps above still give the highlights, and both parts of the light on a slope.
 */
type Level = number | readonly [number, number, number];
const FACES: readonly [Level, Level][] = [
	[133, 99],
	[122, 57],
	[124, 54],
	[107, 35],
	[110, 16],
	[128, 128],
	[
		[112, 109, 98],
		[20, 18, 16],
	],
	[
		[108, 101, 85],
		[33, 29, 21],
	],
	[
		[110, 89, 69],
		[16, 15, 8],
	],
	[
		[128, 127, 134],
		[23, 23, 24],
	],
	[
		[86, 96, 112],
		[21, 26, 30],
	],
	[128, 128],
	[126, 32],
	[128, 128],
	[128, 192],
];

/** How a `BevelMaterialType` answers the light. Numbers not given are 0. */
interface Material {
	/** How sharp and how strong the lamps are reflected. */
	sharp: number;
	shine: number;
	/** The color itself, the same in every light. */
	flat?: 1;
	/** A surface seen from the side is darker: how much, and how close to the edge. */
	dark?: readonly [number, number];
	/** It takes on this much of its own color there. */
	edge?: readonly [number, number];
	/** Reflections also bring out the color of the surface. */
	metal?: number;
	/** No reflection of a lamp behind the surface, and up to a cosine of 1 / `lost` a weaker one. */
	lost?: number;
	/** How much covers what lies behind, facing the viewer and seen from the side. */
	cover?: readonly [number, number];
	/** How the walls of a depth differ. Where the front takes on its own color, they get white. */
	side?: Side;
}
interface Side extends Omit<Partial<Material>, 'side'> {
	/** The white they take on when seen from the side, as in `edge`. */
	pale?: readonly [number, number];
	/** How much of the light brings out their color, and how much of it is white. */
	tint?: number;
	chalk?: number;
}
const PLAIN: Material = { sharp: 40, shine: 1 };
/**
 * The materials 1 to 11, fitted to domes in grey and black in the lights 1 and 5, and the walls to drums
 * in three colors, turned eight ways.
 */
const MATERIALS: readonly Material[] = [
	{ sharp: 1, shine: 0 },
	{ sharp: 7.6, shine: 0.29 },
	{ sharp: 11.3, shine: 0.56 },
	{
		sharp: 11.4,
		shine: 0.48,
		dark: [0.83, 3.7],
		edge: [0.73, 3.7],
		metal: 0.85,
		side: { sharp: 12, shine: 1.4, dark: [0.86, 3.65], pale: [0.91, 3.9], metal: 0 },
	},
	{ sharp: 40, shine: 1, dark: [0.91, 1.9] },
	{
		sharp: 40,
		shine: 1,
		dark: [1.17, 4.4],
		edge: [1.42, 4.9],
		side: { dark: [0.95, 3.8], pale: [0.97, 3.9] },
	},
	{ sharp: 40, shine: 0.45, flat: 1, dark: [1, 3.9] },
	// The wire frame: nothing but a thin black outline, see `WIRE_FRAME`.
	{ sharp: 1, shine: 0, cover: [0, 0] },
	{
		sharp: 2.4,
		shine: 0.3,
		dark: [1, 2],
		edge: [1, 2],
		lost: 2,
		side: {
			sharp: 6.2,
			shine: 0.31,
			dark: [0.95, 1.7],
			pale: [0.96, 2],
			lost: 4.2,
			tint: 0.52,
			chalk: 0.565,
		},
	},
	{
		sharp: 2.3,
		shine: 0.48,
		dark: [0.19, 0.5],
		edge: [0.34, 1.1],
		cover: [0.7, 0],
		side: { sharp: 4.4, shine: 0.53, dark: [0.35, 0.57], pale: [0.6, 1.55], chalk: 0.095 },
	},
	{
		sharp: 19,
		shine: 1.97,
		dark: [0.29, 4.2],
		cover: [0.1, 1],
		side: { sharp: 15, shine: 1.04, dark: [0, 1] },
	},
];
/** The clear materials, through which the walls behind a shape are seen. */
export const isClear = (material: number | undefined): boolean =>
	material === 10 || material === 11;

export interface Lit {
	/** What the color of the surface is multiplied with, and what is added to it (1 is white). */
	times: [number, number, number];
	plus: [number, number, number];
	/** 0 for a clear surface to 1. */
	cover: number;
}
/** The light on a surface facing `n`, for a viewer in the direction `v`, both one unit long. */
export type Light = (
	nx: number,
	ny: number,
	nz: number,
	vx: number,
	vy: number,
	vz: number,
	lit: Lit,
) => void;

/** Steps of a table for the power of a cosine, which is worked out for every point. */
const COSINES = 4096;
/** The tables of the materials. */
const powersOf = new Map<Material, Float64Array>();
/** The materials of walls that have one of their own. */
const SIDES = new Map(
	MATERIALS.flatMap((front): [Material, Material & Side][] =>
		front.side ? [[front, { ...front, edge: [0, 1], ...front.side }]] : [],
	),
);

/**
 * The light on a shape; `lamps` is how that is turned under them, and none for a flat shape. `walls` is
 * for the sides of its depth. Those that face away show their outer side, through what is in front.
 */
export function shapeLight(bevel: Partial<VisioBevel>, lamps?: Lamps, walls = false): Light {
	const [even, ...rig] = RIGS[(bevel.lighting ?? 1) - 1] ?? RIGS[0]!;
	const front = MATERIALS[(bevel.material ?? 0) - 1] ?? PLAIN;
	const faces =
		!walls && (front === PLAIN || bevel.material === 1)
			? FACES[(bevel.lighting ?? 1) - 1]
			: undefined;
	const material: Material & Side = (walls && SIDES.get(front)) || front;
	const { sharp, shine, flat, dark, edge, metal = 0, cover, lost } = material;
	const { pale, tint = 1, chalk = 0 } = material;
	const grey = even!.length === 1;
	const [cos, sin] = [Math.cos(bevel.lightingAngle ?? 0), Math.sin(bevel.lightingAngle ?? 0)];
	const rgb = (values: readonly number[], at: number): [number, number, number] =>
		grey
			? [values[at]!, values[at]!, values[at]!]
			: [values[at]!, values[at + 1]!, values[at + 2]!];
	const base = rgb(even!, 0);
	const [a, b, c, d] = lamps ?? [1, 0, 0, 1];
	// Nine numbers a lamp: the direction to it, its light and its reflection.
	const all = Float64Array.from(
		rig.flatMap((lamp) => {
			// The angle turns the lamps clockwise.
			const x = lamp[0]! * cos + lamp[1]! * sin;
			const y = lamp[1]! * cos - lamp[0]! * sin;
			return [a * x + b * y, c * x + d * y, lamp[2]!, ...rgb(lamp, 3), ...rgb(lamp, grey ? 4 : 6)];
		}),
	);
	let table = powersOf.get(material);
	if (!table) {
		table = new Float64Array(COSINES + 2);
		for (const i of table.keys()) table[i] = shine * Math.min(1, i / COSINES) ** sharp;
		powersOf.set(material, table);
	}
	const powers = table;
	const channels = grey ? 1 : 3;
	// Called for every point of a bevel.
	return (nx, ny, nz, vx, vy, vz, lit) => {
		const { times, plus } = lit;
		const face = nx === 0 && ny === 0 ? faces?.[nz > 0 ? 0 : 1] : undefined;
		for (let c = 0; c < channels; c++) {
			times[c] =
				face !== undefined
					? (typeof face === 'number' ? face : face[c]!) / 128
					: flat
						? 1
						: base[c]!;
			plus[c] = 0;
		}
		for (let i = 0; i < all.length; i += 9) {
			const facing = nx * all[i]! + ny * all[i + 1]! + nz * all[i + 2]!;
			if (facing > 0 && !flat && face === undefined)
				for (let c = 0; c < channels; c++) times[c]! += facing * all[i + 3 + c]!;
			// The lamp in the mirror of the surface, against the viewer.
			const cosine =
				2 * facing * (nx * vx + ny * vy + nz * vz) -
				(all[i]! * vx + all[i + 1]! * vy + all[i + 2]! * vz);
			if (cosine <= 0) continue;
			const at = Math.min(1, cosine) * COSINES;
			const step = Math.trunc(at);
			let power = powers[step]! + (powers[step + 1]! - powers[step]!) * (at - step);
			if (lost) power *= Math.max(0, Math.min(1, facing * lost));
			if (power > 1e-3) for (let c = 0; c < channels; c++) plus[c]! += power * all[i + 6 + c]!;
		}
		const aside = 1 - Math.min(1, Math.abs(nx * vx + ny * vy + nz * vz));
		const shade = dark ? Math.max(0, 1 - dark[0] * aside ** dark[1]) : 1;
		const rim = edge ? edge[0] * aside ** edge[1] : 0;
		const white = pale ? pale[0] * aside ** pale[1] : 0;
		for (let c = 0; c < 3; c++) {
			if (c >= channels) {
				times[c] = times[0]!;
				plus[c] = plus[0]!;
			} else {
				const own = times[c]! * shade;
				times[c] = own * tint + rim + metal * plus[c]!;
				plus[c] = plus[c]! + own * chalk + white;
			}
		}
		lit.cover = cover ? cover[0] + (cover[1] - cover[0]) * aside : 1;
	};
}
export const newLit = (): Lit => ({ times: [1, 1, 1], plus: [0, 0, 0], cover: 1 });
