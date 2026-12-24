import { tooLarge } from './source-model';

type NumberArray = Float64Array | Float32Array | Uint32Array | Int32Array;

/** Small, since a crafted 3MF can hold many thousands of nearly empty meshes. */
const FIRST_SIZE = 16;

/** A typed array that doubles as it fills, up to `limit` values. */
export class GrowingArray<T extends NumberArray> {
	#values: T;
	length = 0;

	constructor(
		private readonly make: (size: number) => T,
		private readonly limit: number,
		private readonly what: string,
	) {
		this.#values = make(Math.min(FIRST_SIZE, limit));
	}

	push(value: number): void {
		if (this.length === this.#values.length) this.#grow();
		this.#values[this.length++] = value;
	}

	at(index: number): number {
		return this.#values[index]!;
	}

	/** The filled part, sharing the storage. */
	view(): T {
		return this.#values.subarray(0, this.length) as T;
	}

	#grow(): void {
		if (this.length >= this.limit) tooLarge(`The model has too many ${this.what}.`);
		const next = this.make(Math.min(this.limit, this.length * 2));
		next.set(this.#values);
		this.#values = next;
	}
}

export const growingFloat64 = (limit: number, what: string) =>
	new GrowingArray((size) => new Float64Array(size), limit, what);
export const growingFloat32 = (limit: number, what: string) =>
	new GrowingArray((size) => new Float32Array(size), limit, what);
export const growingUint32 = (limit: number, what: string) =>
	new GrowingArray((size) => new Uint32Array(size), limit, what);
export const growingInt32 = (limit: number, what: string) =>
	new GrowingArray((size) => new Int32Array(size), limit, what);
