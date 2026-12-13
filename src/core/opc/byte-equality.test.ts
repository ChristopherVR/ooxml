import { describe, expect, it } from 'vitest';

import { equalByteSlices } from './byte-equality';

function slice(length: number, offset: number, padding: number): Uint8Array {
	const padded = new Uint8Array(offset + length + 5).fill(padding);
	const bytes = padded.subarray(offset, offset + length);
	for (let i = 0; i < bytes.length; i++) bytes[i] = (i * 19) & 255;
	return bytes;
}

describe('package byte equality', () => {
	it.each([0, 1, 4, 63, 64, 65, 66, 67, 68, 1027])(
		'compares %d bytes across unequal alignments and padding',
		(length) => {
			const a = slice(length, 1, 44);
			const b = slice(length, 2, 91);
			expect(equalByteSlices(a, b)).toBe(true);
			expect(equalByteSlices(a, b.subarray(0, -1))).toBe(length === 0);
			for (const index of new Set([0, 3, 4, (length & ~3) - 1, length - 1])) {
				if (index < 0 || index >= length) continue;
				const changed = b.slice();
				changed[index] = b[index]! ^ 1;
				expect(equalByteSlices(a, changed)).toBe(false);
			}
		},
	);
});
