/**
 * Mesh shadings (ISO 32000-1 sections 8.7.4.5.5 to 8.7.4.5.8) read from their streams: free-form
 * and lattice triangle meshes (Types 4 and 5) as vertices and triangles, Coons and tensor-product
 * patch meshes (Types 6 and 7) as patches of sixteen control points. DOM-free.
 */

/** The dictionary entries a mesh stream is read with, checked by `meshLayout`. */
export interface MeshLayout {
	type: 4 | 5 | 6 | 7;
	coordinateBits: number;
	componentBits: number;
	flagBits: number;
	/** Low and high of x, y and each colour value. */
	decode: number[];
	/** Values a colour is given as: the colour space's components, or one for a function. */
	components: number;
	/** Vertices in a row of a Type 5 mesh. */
	perRow: number;
}

export interface TriangleMesh {
	kind: 'triangles';
	/** x and y of each vertex. */
	points: number[];
	/** The colour values of each vertex, one vertex after the other. */
	colors: number[];
	/** Three vertex numbers for each triangle. */
	triangles: number[];
}

export interface PatchMesh {
	kind: 'patches';
	/** 32 numbers a patch: x and y of the control points p00, p01 .. p33 (column, then row). */
	points: number[];
	/** Four colours a patch, at the corners (u, v) = (0, 0), (0, 1), (1, 1) and (1, 0). */
	colors: number[];
}

export type Mesh = TriangleMesh | PatchMesh;

/** Most vertices, and control points of patches, one mesh is read for. */
const MAX_POINTS = 1_000_000;
/** Most colour values one mesh is read for. */
const MAX_COLOR_VALUES = 8_000_000;

const COORDINATE_BITS = [1, 2, 4, 8, 12, 16, 24, 32];
const COMPONENT_BITS = [1, 2, 4, 8, 12, 16];

/** The layout, or undefined when an entry is missing or not one the format allows. */
export function meshLayout(entry: {
	type: number;
	coordinateBits: unknown;
	componentBits: unknown;
	flagBits: unknown;
	perRow: unknown;
	decode: readonly number[];
	components: number;
}): MeshLayout | undefined {
	const { type, coordinateBits, componentBits, flagBits, perRow, decode, components } = entry;
	if (type !== 4 && type !== 5 && type !== 6 && type !== 7) return undefined;
	if (!COORDINATE_BITS.includes(coordinateBits as number)) return undefined;
	if (!COMPONENT_BITS.includes(componentBits as number)) return undefined;
	if (type !== 5 && ![2, 4, 8].includes(flagBits as number)) return undefined;
	if (type === 5 && !(Number.isInteger(perRow) && (perRow as number) >= 2)) return undefined;
	if (decode.length < 4 + 2 * components || !decode.every(Number.isFinite)) return undefined;
	return {
		type,
		coordinateBits: coordinateBits as number,
		componentBits: componentBits as number,
		flagBits: flagBits as number,
		perRow: perRow as number,
		decode: [...decode],
		components,
	};
}

/** Reads the bits of a mesh stream: flags, points and colours. */
class MeshReader {
	#at = 0;
	readonly #end: number;

	constructor(
		readonly data: Uint8Array,
		readonly layout: MeshLayout,
	) {
		this.#end = data.length * 8;
	}

	/** Whether `bits` more are there. */
	has(bits: number): boolean {
		return this.#at + bits <= this.#end;
	}

	#bits(count: number): number {
		let value = 0;
		for (let left = count; left > 0;) {
			const free = 8 - (this.#at & 7);
			const take = Math.min(free, left);
			const byte = this.data[this.#at >> 3] ?? 0;
			// Up to 32 bits, so the value is built by multiplying rather than by shifting.
			value = value * 2 ** take + ((byte >> (free - take)) & ((1 << take) - 1));
			this.#at += take;
			left -= take;
		}
		return value;
	}

	#value(bits: number, entry: number): number {
		const [low, high] = [this.layout.decode[entry]!, this.layout.decode[entry + 1]!];
		return low + (this.#bits(bits) * (high - low)) / (2 ** bits - 1);
	}

	flag(): number {
		return this.#bits(this.layout.flagBits) & 3;
	}

	point(out: number[]): void {
		out.push(this.#value(this.layout.coordinateBits, 0));
		out.push(this.#value(this.layout.coordinateBits, 2));
	}

	color(out: number[]): void {
		for (let index = 0; index < this.layout.components; index++)
			out.push(this.#value(this.layout.componentBits, 4 + 2 * index));
	}

	/** Vertices and patches start on whole bytes. */
	align(): void {
		this.#at = (this.#at + 7) & ~7;
	}
}

/**
 * Reads a mesh; what a damaged or cut-off stream still holds is kept. Undefined for a mesh of more
 * than is read, which would show in part.
 */
export function readMesh(data: Uint8Array, layout: MeshLayout): Mesh | undefined {
	// Bits are counted in 32-bit numbers.
	if (data.length > 128 * 1024 * 1024) return undefined;
	const reader = new MeshReader(data, layout);
	return layout.type < 6 ? readTriangles(reader) : readPatches(reader);
}

const isOver = ({ points, colors }: Mesh) =>
	points.length > 2 * MAX_POINTS || colors.length > MAX_COLOR_VALUES;

function readTriangles(reader: MeshReader): TriangleMesh | undefined {
	const { layout } = reader;
	const mesh: TriangleMesh = { kind: 'triangles', points: [], colors: [], triangles: [] };
	const free = layout.type === 4;
	const vertexBits =
		(free ? layout.flagBits : 0) +
		2 * layout.coordinateBits +
		layout.components * layout.componentBits;
	let count = 0;
	const vertex = (): number => {
		reader.point(mesh.points);
		reader.color(mesh.colors);
		reader.align();
		return count++;
	};
	if (free) {
		let last: [number, number, number] | undefined;
		while (reader.has(vertexBits)) {
			if (isOver(mesh)) return undefined;
			const flag = reader.flag();
			const next = vertex();
			if (last && flag === 1) last = [last[1], last[2], next];
			else if (last && flag === 2) last = [last[0], last[2], next];
			else {
				// A new triangle: two more vertices, whose own flags say nothing.
				const corners = [next];
				while (corners.length < 3 && reader.has(vertexBits)) {
					reader.flag();
					corners.push(vertex());
				}
				if (corners.length < 3) break;
				last = corners as [number, number, number];
			}
			mesh.triangles.push(...last);
		}
		return mesh;
	}
	while (reader.has(vertexBits)) {
		if (isOver(mesh)) return undefined;
		vertex();
	}
	const { perRow } = layout;
	for (let row = 1; (row + 1) * perRow <= count; row++)
		for (let column = 1; column < perRow; column++) {
			const at = row * perRow + column;
			mesh.triangles.push(at - perRow - 1, at - perRow, at - 1, at - perRow, at - 1, at);
		}
	return mesh;
}

/** Where the points of a patch stand in the stream: around the edge, then the inner four. */
const STREAM_ORDER = [0, 1, 2, 3, 7, 11, 15, 14, 13, 12, 8, 4, 5, 6, 10, 9];

function readPatches(reader: MeshReader): PatchMesh | undefined {
	const { layout } = reader;
	const mesh: PatchMesh = { kind: 'patches', points: [], colors: [] };
	const size = layout.type === 6 ? 12 : 16;
	const { components } = layout;
	const bitsFor = (points: number, colors: number) =>
		points * 2 * layout.coordinateBits + colors * components * layout.componentBits;
	/** The points around the edge and the colours of the patch before, which a flag continues. */
	let edge: number[] = [];
	let corners: number[] = [];
	while (reader.has(layout.flagBits)) {
		if (isOver(mesh)) return undefined;
		const flag = reader.flag();
		const shared = flag && edge.length ? flag : 0;
		if (!reader.has(shared ? bitsFor(size - 4, 2) : bitsFor(size, 4))) break;
		const points: number[] = [];
		const colors: number[] = [];
		if (shared) {
			// The new patch starts with an edge of the last one: from its corner `flag` to the next.
			for (let index = 0; index < 4; index++) {
				const at = ((shared * 3 + index) % 12) * 2;
				points.push(edge[at]!, edge[at + 1]!);
			}
			for (const corner of [shared, (shared + 1) % 4])
				colors.push(...corners.slice(corner * components, (corner + 1) * components));
		}
		while (points.length < size * 2) reader.point(points);
		while (colors.length < 4 * components) reader.color(colors);
		reader.align();
		[edge, corners] = [points, colors];
		mesh.points.push(...tensorPoints(points));
		mesh.colors.push(...colors);
	}
	return mesh;
}

/** Control points in rows of u, with the inner ones a Coons patch leaves to its edges. */
function tensorPoints(stream: readonly number[]): number[] {
	const out = Array.from<number>({ length: 32 }).fill(0);
	for (let index = 0; index * 2 < stream.length; index++) {
		out[STREAM_ORDER[index]! * 2] = stream[index * 2]!;
		out[STREAM_ORDER[index]! * 2 + 1] = stream[index * 2 + 1]!;
	}
	if (stream.length < 32)
		for (const [i, j] of [
			[1, 1],
			[1, 2],
			[2, 1],
			[2, 2],
		] as const)
			for (const axis of [0, 1]) {
				const p = (row: number, column: number) => out[(row * 4 + column) * 2 + axis]!;
				// The corner this point is next to, and the ones across from it.
				const [near, far] = [i === 1 ? 0 : 3, i === 1 ? 3 : 0];
				const [close, away] = [j === 1 ? 0 : 3, j === 1 ? 3 : 0];
				out[(i * 4 + j) * 2 + axis] =
					(-4 * p(near, close) +
						6 * (p(near, j) + p(i, close)) -
						2 * (p(near, away) + p(far, close)) +
						3 * (p(far, j) + p(i, away)) -
						p(far, away)) /
					9;
			}
	return out;
}
