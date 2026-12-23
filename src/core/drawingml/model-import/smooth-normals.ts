import { growingFloat32 } from './grow';
import { MODEL_IMPORT_LIMITS, type SourceMesh } from './source-model';

/**
 * Normals for the corners that name none but belong to a smoothing group: the mean of the faces of
 * that group around the vertex, weighed by their angle there, so that how a polygon was cut into
 * triangles does not show. Group 0 stays flat.
 */
export function smoothNormals(
	positions: Float64Array,
	corners: Uint32Array,
	groups: Int32Array,
	given: Float32Array,
	cornerNormals: Int32Array,
): Pick<SourceMesh, 'normals' | 'cornerNormals'> {
	const members = new Map<number, number[]>();
	groups.forEach((group, triangle) => {
		if (!group || cornerNormals.subarray(triangle * 3, triangle * 3 + 3).every((n) => n >= 0))
			return;
		const list = members.get(group);
		if (list) list.push(triangle);
		else members.set(group, [triangle]);
	});
	if (!members.size) return { normals: given, cornerNormals };

	const added = growingFloat32(MODEL_IMPORT_LIMITS.triangles * 9, 'normals');
	const firstAdded = given.length / 3;
	/** The normal of each vertex in the group at hand, plus one; 0 for a vertex not met yet. */
	const slots = new Int32Array(positions.length / 3);
	const face = [0, 0, 0];
	const angles = [0, 0, 0];
	for (const triangles of members.values()) {
		for (const triangle of triangles) {
			if (!measureFace(positions, corners, triangle * 3, face, angles)) continue;
			for (let i = triangle * 3; i < triangle * 3 + 3; i++) {
				const vertex = corners[i]!;
				if (!slots[vertex]) {
					slots[vertex] = added.length / 3 + 1;
					for (let axis = 0; axis < 3; axis++) added.push(0);
				}
				const values = added.view();
				const at = (slots[vertex] - 1) * 3;
				for (let axis = 0; axis < 3; axis++)
					values[at + axis]! += face[axis]! * angles[i - triangle * 3]!;
				if (cornerNormals[i]! < 0) cornerNormals[i] = firstAdded + slots[vertex] - 1;
			}
		}
		for (const triangle of triangles)
			for (let i = triangle * 3; i < triangle * 3 + 3; i++) slots[corners[i]!] = 0;
	}
	const normals = new Float32Array(given.length + added.length);
	normals.set(given);
	normals.set(added.view(), given.length);
	return { normals, cornerNormals };
}

/** The unit normal of a triangle and the angles at its corners; false when it has no area. */
function measureFace(
	positions: Float64Array,
	corners: Uint32Array,
	first: number,
	normal: number[],
	angles: number[],
): boolean {
	const edge = (from: number, to: number) => {
		const [a, b] = [corners[first + from]! * 3, corners[first + to]! * 3];
		return [0, 1, 2].map((axis) => positions[b + axis]! - positions[a + axis]!);
	};
	for (let i = 0; i < 3; i++) {
		const [ux, uy, uz] = edge(i, (i + 1) % 3) as [number, number, number];
		const [vx, vy, vz] = edge(i, (i + 2) % 3) as [number, number, number];
		const cross = [uy * vz - uz * vy, uz * vx - ux * vz, ux * vy - uy * vx];
		const length = Math.hypot(...cross);
		if (!(length > 0)) return false;
		angles[i] = Math.atan2(length, ux * vx + uy * vy + uz * vz);
		if (i === 0) for (let axis = 0; axis < 3; axis++) normal[axis] = cross[axis]! / length;
	}
	return true;
}
