const IDENTITY = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1];

type Json = Record<string, unknown>;

const object = (value: unknown): Json =>
	value && typeof value === 'object' ? (value as Json) : {};
const list = (value: unknown): readonly unknown[] => (Array.isArray(value) ? value : []);
const numbers = (value: unknown, count: number, fallback: readonly number[]): readonly number[] =>
	Array.isArray(value) && value.length === count && value.every((n) => Number.isFinite(n))
		? (value as number[])
		: fallback;

/**
 * The longest side, in metres, of the box around the scene of a GLB that `isSelfContainedGlb`
 * accepted, from the bounds its position accessors state; undefined when they give none, or when
 * joints place a mesh, whose size those bounds do not tell.
 */
export function glbSize(glb: Uint8Array): number | undefined {
	const view = new DataView(glb.buffer, glb.byteOffset, glb.byteLength);
	const json = object(
		JSON.parse(new TextDecoder().decode(glb.subarray(20, 20 + view.getUint32(12, true)))),
	);
	const nodes = list(json['nodes']);
	const meshes = list(json['meshes']);
	const accessors = list(json['accessors']);
	const scenes = list(json['scenes']);
	const low = [Infinity, Infinity, Infinity];
	const high = [-Infinity, -Infinity, -Infinity];

	/** The box around each mesh that was met, so nodes that repeat one cost nothing more. */
	const boxes = new Map<number, Box>();
	const boxOf = (index: number): Box => {
		let box = boxes.get(index);
		if (!box) boxes.set(index, (box = meshBox(meshes[index], accessors)));
		return box;
	};

	const roots = list(object(scenes[Number(json['scene'] ?? 0)])['nodes']);
	const pending = roots.map((index) => ({ index: Number(index), matrix: IDENTITY }));
	// A node has one parent (glTF 2.0, 3.5.2), so one met again is a damaged or hostile file.
	const seen = new Set<number>();
	for (let next = pending.pop(); next; next = pending.pop()) {
		if (seen.has(next.index)) continue;
		seen.add(next.index);
		const node = object(nodes[next.index]);
		const matrix = multiply(next.matrix, nodeMatrix(node));
		for (const child of list(node['children'])) pending.push({ index: Number(child), matrix });
		if (node['mesh'] === undefined) continue;
		if (node['skin'] !== undefined) return undefined;
		const { min, max } = boxOf(Number(node['mesh']));
		if (min[0]! > max[0]!) continue;
		for (let axis = 0; axis < 3; axis++) {
			let from = matrix[12 + axis]!;
			let to = from;
			for (let i = 0; i < 3; i++) {
				const [a, b] = [matrix[i * 4 + axis]! * min[i]!, matrix[i * 4 + axis]! * max[i]!];
				from += Math.min(a, b);
				to += Math.max(a, b);
			}
			low[axis] = Math.min(low[axis]!, from);
			high[axis] = Math.max(high[axis]!, to);
		}
	}
	const size = Math.max(...high.map((value, axis) => value - low[axis]!));
	return size > 0 && Number.isFinite(size) ? size : undefined;
}

interface Box {
	readonly min: number[];
	readonly max: number[];
}

/** What a normalised integer is divided by (glTF 2.0, 3.6.2.2); stated bounds are not divided. */
const NORMALIZED: ReadonlyMap<unknown, number> = new Map([
	[5120, 127],
	[5121, 255],
	[5122, 32767],
	[5123, 65535],
]);

/** The box around the primitives of a mesh; `min` is above `max` when none states its bounds. */
function meshBox(mesh: unknown, accessors: readonly unknown[]): Box {
	const box: Box = {
		min: [Infinity, Infinity, Infinity],
		max: [-Infinity, -Infinity, -Infinity],
	};
	for (const primitive of list(object(mesh)['primitives'])) {
		const position = object(object(primitive)['attributes'])['POSITION'];
		const accessor = object(accessors[Number(position)]);
		const min = numbers(accessor['min'], 3, []);
		const max = numbers(accessor['max'], 3, []);
		if (!min.length || !max.length) continue;
		const scale =
			accessor['normalized'] === true ? (NORMALIZED.get(accessor['componentType']) ?? 1) : 1;
		for (let axis = 0; axis < 3; axis++) {
			box.min[axis] = Math.min(box.min[axis]!, min[axis]! / scale);
			box.max[axis] = Math.max(box.max[axis]!, max[axis]! / scale);
		}
	}
	return box;
}

/** Column-major, as glTF has it, from `matrix` or from translation, rotation and scale. */
function nodeMatrix(node: Json): readonly number[] {
	if (node['matrix']) return numbers(node['matrix'], 16, IDENTITY);
	const [tx, ty, tz] = numbers(node['translation'], 3, [0, 0, 0]) as [number, number, number];
	const [x, y, z, w] = numbers(node['rotation'], 4, [0, 0, 0, 1]) as number[] as [
		number,
		number,
		number,
		number,
	];
	const [sx, sy, sz] = numbers(node['scale'], 3, [1, 1, 1]) as [number, number, number];
	return [
		(1 - 2 * (y * y + z * z)) * sx,
		2 * (x * y + z * w) * sx,
		2 * (x * z - y * w) * sx,
		0,
		2 * (x * y - z * w) * sy,
		(1 - 2 * (x * x + z * z)) * sy,
		2 * (y * z + x * w) * sy,
		0,
		2 * (x * z + y * w) * sz,
		2 * (y * z - x * w) * sz,
		(1 - 2 * (x * x + y * y)) * sz,
		0,
		tx,
		ty,
		tz,
		1,
	];
}

function multiply(a: readonly number[], b: readonly number[]): number[] {
	const result: number[] = [];
	for (let column = 0; column < 4; column++)
		for (let row = 0; row < 4; row++) {
			let value = 0;
			for (let i = 0; i < 4; i++) value += a[i * 4 + row]! * b[column * 4 + i]!;
			result.push(value);
		}
	return result;
}
