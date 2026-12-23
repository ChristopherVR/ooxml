import { PrimitiveBuilder } from './primitive-builder';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	ModelImportError,
	tooLarge,
	type SourceMesh,
	type SourceModel,
	type SourceTransform,
} from './source-model';

/** Above this many triangles, flat faces leave their normals to the reader (see below). */
const FLAT_NORMAL_TRIANGLES = 200_000;
const FLOAT_MAX = 3.4e38;
const NO_UV_TRANSFORM = [1, 1, 0, 0] as const;

type Point = [number, number, number];

/**
 * Places every mesh in metres with y up, centred on the origin, and groups its triangles by
 * material and by what their corners carry. The centre is taken off before the numbers become
 * 32-bit, so a survey far from its origin keeps its detail.
 *
 * A face without normals of its own is flat. glTF 2.0 (3.7.2.1) tells a reader to shade a primitive
 * without normals flat too, so a very large model omits them, which lets faces share vertices.
 */
export function buildPrimitives(model: SourceModel): PrimitiveBuilder[] {
	const placed = model.placements.map(({ mesh, transform }) => ({
		mesh,
		matrix: worldMatrix(model, transform),
		moved: !!transform,
	}));
	const triangles = placed.reduce((sum, { mesh }) => sum + mesh.corners.length / 3, 0);
	if (triangles > MODEL_IMPORT_LIMITS.triangles) tooLarge('The model has too many triangles.');
	const center = boundsCenter(placed);
	const writeFlatNormals = triangles <= FLAT_NORMAL_TRIANGLES;
	const builders = new Map<number, PrimitiveBuilder>();
	const points: [Point, Point, Point] = [
		[0, 0, 0],
		[0, 0, 0],
		[0, 0, 0],
	];
	const normal: Point = [0, 0, 0];

	for (const { mesh, matrix, moved } of placed) {
		const mirrored = determinant(matrix) < 0;
		const order = mirrored ? [0, 2, 1] : [0, 1, 2];
		for (let first = 0; first < mesh.corners.length; first += 3) {
			for (let i = 0; i < 3; i++) {
				const point = points[i]!;
				place(mesh.positions, mesh.corners[first + order[i]!]!, matrix, point);
				for (let axis = 0; axis < 3; axis++) {
					point[axis] = Math.fround(point[axis]! - center[axis]!);
					if (!Number.isFinite(point[axis])) damaged('The model is too large to place.');
				}
			}
			if (!faceNormal(points, normal)) continue;
			const material = mesh.materials?.[first / 3] ?? -1;
			const own = !moved && hasAll(mesh.cornerNormals, first);
			const uvTransform = model.materials[material]?.uvTransform ?? NO_UV_TRANSFORM;
			const layout = {
				normals: own || writeFlatNormals,
				uvs: model.materials[material]?.texture !== undefined,
				colors: hasAll(mesh.cornerColors, first),
			};
			const key = (material + 1) * 4 + (layout.normals ? 1 : 0) + (layout.colors ? 2 : 0);
			let builder = builders.get(key);
			if (!builder) builders.set(key, (builder = new PrimitiveBuilder(material, layout)));
			for (let i = 0; i < 3; i++) {
				builder.corner.set(points[i]!);
				writeCorner(builder, mesh, first + order[i]!, own, normal, uvTransform);
				builder.add();
			}
			if (builder.byteLength > MODEL_IMPORT_LIMITS.bytes)
				tooLarge('The converted model is too large.');
		}
	}
	if (!builders.size) throw new ModelImportError('empty', 'The file holds no surface.');
	return [...builders.values()];
}

function writeCorner(
	builder: PrimitiveBuilder,
	mesh: SourceMesh,
	corner: number,
	own: boolean,
	face: Point,
	uvTransform: readonly [number, number, number, number],
): void {
	const target = builder.corner;
	let at = 3;
	if (builder.layout.normals) {
		const index = own ? mesh.cornerNormals![corner]! * 3 : 0;
		const x = own ? mesh.normals![index]! : 0;
		const y = own ? mesh.normals![index + 1]! : 0;
		const z = own ? mesh.normals![index + 2]! : 0;
		const length = Math.hypot(x, y, z);
		target[at++] = length > 0 ? x / length : face[0];
		target[at++] = length > 0 ? y / length : face[1];
		target[at++] = length > 0 ? z / length : face[2];
	}
	if (builder.layout.uvs) {
		const index = mesh.cornerUvs?.[corner] ?? -1;
		const [scaleU, scaleV, offsetU, offsetV] = uvTransform;
		const u = index < 0 ? 0 : mesh.uvs![index * 2]! * scaleU + offsetU;
		const v = index < 0 ? 0 : mesh.uvs![index * 2 + 1]! * scaleV + offsetV;
		target[at++] = u;
		target[at++] = 1 - v;
		if (!Number.isFinite(target[at - 1]! + target[at - 2]!))
			damaged('A texture coordinate is too large.');
	}
	if (builder.layout.colors) {
		const index = mesh.cornerColors![corner]! * 4;
		for (let i = 0; i < 4; i++) target[at++] = mesh.colors![index + i]!;
	}
}

const hasAll = (corners: Int32Array | undefined, first: number): boolean =>
	!!corners && corners[first]! >= 0 && corners[first + 1]! >= 0 && corners[first + 2]! >= 0;

/** Source units and axes to metres with y up: a z-up model turns a quarter about x. */
function worldMatrix(model: SourceModel, transform?: SourceTransform): number[] {
	const source = transform ?? [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0];
	const scale = model.metresPerUnit;
	const matrix: number[] = [];
	for (let row = 0; row < 12; row += 3) {
		const [x, y, z] = [source[row]! * scale, source[row + 1]! * scale, source[row + 2]! * scale];
		matrix.push(...(model.up === 'z' ? [x, z, -y] : [x, y, z]));
	}
	return matrix;
}

function determinant(m: readonly number[]): number {
	return (
		m[0]! * (m[4]! * m[8]! - m[5]! * m[7]!) -
		m[1]! * (m[3]! * m[8]! - m[5]! * m[6]!) +
		m[2]! * (m[3]! * m[7]! - m[4]! * m[6]!)
	);
}

function place(positions: Float64Array, index: number, m: readonly number[], out: Point): void {
	const x = positions[index * 3]!;
	const y = positions[index * 3 + 1]!;
	const z = positions[index * 3 + 2]!;
	for (let axis = 0; axis < 3; axis++)
		out[axis] = x * m[axis]! + y * m[axis + 3]! + z * m[axis + 6]! + m[axis + 9]!;
}

function boundsCenter(placed: readonly { mesh: SourceMesh; matrix: readonly number[] }[]): Point {
	const low: Point = [Infinity, Infinity, Infinity];
	const high: Point = [-Infinity, -Infinity, -Infinity];
	const point: Point = [0, 0, 0];
	for (const { mesh, matrix } of placed)
		for (const index of mesh.corners) {
			place(mesh.positions, index, matrix, point);
			for (let axis = 0; axis < 3; axis++) {
				const value = point[axis]!;
				if (!(Math.abs(value) < FLOAT_MAX)) damaged('The model is too large to place.');
				if (value < low[axis]!) low[axis] = value;
				if (value > high[axis]!) high[axis] = value;
			}
		}
	return [0, 1, 2].map((axis) =>
		high[axis]! >= low[axis]! ? low[axis]! / 2 + high[axis]! / 2 : 0,
	) as Point;
}

/** The unit normal by the winding, rounded so faces in one plane share it; false for no area. */
function faceNormal([a, b, c]: readonly [Point, Point, Point], out: Point): boolean {
	const [ux, uy, uz] = [b[0] - a[0], b[1] - a[1], b[2] - a[2]];
	const [vx, vy, vz] = [c[0] - a[0], c[1] - a[1], c[2] - a[2]];
	const x = uy * vz - uz * vy;
	const y = uz * vx - ux * vz;
	const z = ux * vy - uy * vx;
	const length = Math.hypot(x, y, z);
	if (!(length > 0)) return false;
	out[0] = Math.round((x / length) * 1e5) / 1e5;
	out[1] = Math.round((y / length) * 1e5) / 1e5;
	out[2] = Math.round((z / length) * 1e5) / 1e5;
	return true;
}
