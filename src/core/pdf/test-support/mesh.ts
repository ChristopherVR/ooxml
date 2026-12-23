import { stream } from './build';

/** Writes numbers of any size up to 32 bits after each other. */
class Bits {
	readonly #bytes: number[] = [];
	#free = 0;

	push(value: number, count: number): void {
		for (let bit = count - 1; bit >= 0; bit--) {
			if (!this.#free) {
				this.#bytes.push(0);
				this.#free = 8;
			}
			this.#free--;
			if (Math.floor(value / 2 ** bit) % 2) this.#bytes[this.#bytes.length - 1]! |= 1 << this.#free;
		}
	}

	align(): void {
		this.#free = 0;
	}

	get bytes(): Uint8Array {
		return Uint8Array.from(this.#bytes);
	}
}

export interface MeshRecord {
	flag?: number;
	points: [x: number, y: number][];
	/** Values from 0 to 1. */
	colors: number[][];
}

/**
 * A mesh shading: one record for each vertex (Types 4 and 5) or patch (Types 6 and 7), with
 * coordinates from 0 to `size`.
 */
export function meshStream(
	type: number,
	records: readonly MeshRecord[],
	{
		size = 300,
		space = '/DeviceRGB',
		components = 3,
		coordinateBits = 16,
		componentBits = 8,
		flagBits = 8,
		more = '',
	} = {},
): Uint8Array {
	const bits = new Bits();
	for (const { flag, points, colors } of records) {
		if (type !== 5) bits.push(flag ?? 0, flagBits);
		for (const value of points.flat())
			bits.push(Math.round((value / size) * (2 ** coordinateBits - 1)), coordinateBits);
		for (const value of colors.flat())
			bits.push(Math.round(value * (2 ** componentBits - 1)), componentBits);
		bits.align();
	}
	return stream(
		`/ShadingType ${type} /ColorSpace ${space} /BitsPerCoordinate ${coordinateBits} ` +
			`/BitsPerComponent ${componentBits} ${type === 5 ? '' : `/BitsPerFlag ${flagBits} `}` +
			`/Decode [0 ${size} 0 ${size}${' 0 1'.repeat(components)}] ${more}`,
		bits.bytes,
	);
}
