import { growingFloat32, growingUint32 } from './grow';
import { MODEL_IMPORT_LIMITS } from './source-model';

/** How far a lookup walks before a corner is stored again: it keeps crafted input linear. */
const MAX_PROBES = 32;

export interface VertexLayout {
	readonly normals: boolean;
	readonly uvs: boolean;
	readonly colors: boolean;
}

/** Collects the corners of one glTF primitive and shares the vertices that are equal. */
export class PrimitiveBuilder {
	readonly stride: number;
	/** The next corner, filled in by the caller: position, then normal, uv and colour as laid out. */
	readonly corner: Float32Array;
	readonly indices = growingUint32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	readonly #bits: Uint32Array;
	readonly #vertices;
	#slots = new Int32Array(2048);
	#count = 0;

	constructor(
		readonly material: number,
		readonly layout: VertexLayout,
	) {
		this.stride = 3 + (layout.normals ? 3 : 0) + (layout.uvs ? 2 : 0) + (layout.colors ? 4 : 0);
		this.corner = new Float32Array(this.stride);
		this.#bits = new Uint32Array(this.corner.buffer);
		this.#vertices = growingFloat32(MODEL_IMPORT_LIMITS.triangles * 3 * this.stride, 'vertices');
	}

	get vertexCount(): number {
		return this.#count;
	}

	/** Every vertex, `stride` numbers each. */
	vertices(): Float32Array {
		return this.#vertices.view();
	}

	/** Bytes this primitive takes in the GLB so far. */
	get byteLength(): number {
		const { normals, uvs, colors } = this.layout;
		const vertex = 12 + (normals ? 12 : 0) + (uvs ? 8 : 0) + (colors ? 8 : 0);
		return this.#count * vertex + this.indices.length * (this.#count > 65535 ? 4 : 2);
	}

	/** Adds the vertex held in `corner` as the next index. */
	add(): void {
		// -0 and 0 are one place.
		for (let i = 0; i < this.stride; i++) this.corner[i]! += 0;
		if (this.#count * 2 >= this.#slots.length) this.#rehash();
		const slot = this.#find();
		if (slot >= 0 && this.#slots[slot]) {
			this.indices.push(this.#slots[slot] - 1);
			return;
		}
		for (let i = 0; i < this.stride; i++) this.#vertices.push(this.corner[i]!);
		this.indices.push(this.#count++);
		if (slot >= 0) this.#slots[slot] = this.#count;
	}

	/** The slot of an equal vertex or the free one for it; -1 when neither is near. */
	#find(): number {
		const mask = this.#slots.length - 1;
		let slot = hashWords(this.#bits, 0, this.stride) & mask;
		for (let probe = 0; probe < MAX_PROBES; probe++) {
			const stored = this.#slots[slot]!;
			if (!stored || this.#equals(stored - 1)) return slot;
			slot = (slot + 1) & mask;
		}
		return -1;
	}

	#equals(vertex: number): boolean {
		const start = vertex * this.stride;
		for (let i = 0; i < this.stride; i++)
			if (this.#vertices.at(start + i) !== this.corner[i]) return false;
		return true;
	}

	#rehash(): void {
		const slots = new Int32Array(this.#slots.length * 2);
		const values = this.#vertices.view();
		const words = new Uint32Array(values.buffer, values.byteOffset, values.length);
		for (let vertex = 0; vertex < this.#count; vertex++) {
			let slot = hashWords(words, vertex * this.stride, this.stride) & (slots.length - 1);
			for (let probe = 0; probe < MAX_PROBES; probe++) {
				if (!slots[slot]) {
					slots[slot] = vertex + 1;
					break;
				}
				slot = (slot + 1) & (slots.length - 1);
			}
		}
		this.#slots = slots;
	}
}

function hashWords(words: Uint32Array, start: number, count: number): number {
	let hash = 0x811c9dc5;
	for (let i = 0; i < count; i++) {
		hash = Math.imul(hash ^ words[start + i]!, 0x9e3779b1);
		hash ^= hash >>> 15;
	}
	// Neighbouring floats differ in few bits, so the last step spreads them over the whole word.
	hash = Math.imul(hash ^ (hash >>> 16), 0x85ebca6b);
	return (hash ^ (hash >>> 13)) >>> 0;
}
