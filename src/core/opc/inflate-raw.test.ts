import { deflateSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { inflateRawCapped, inflateSliceBytes } from './inflate-raw';

class Overflow extends Error {
	constructor(readonly produced: number) {
		super('overflow');
	}
}
const overflow = (produced: number) => new Overflow(produced);

function sample(length: number): Uint8Array {
	const out = new Uint8Array(length);
	let seed = 7;
	for (let i = 0; i < length; i++) {
		seed = (seed * 1103515245 + 12345) >>> 0;
		out[i] = 32 + ((seed >>> 16) % 20);
	}
	return out;
}

describe.each([
	['native', false],
	['script', true],
])('inflateRawCapped (%s)', (_name, scriptOnly) => {
	const options = { scriptOnly };

	it('inflates honest streams of every size to plain Uint8Arrays', () => {
		for (const length of [0, 1, 100, 5000, 70_000, 400_000]) {
			const raw = sample(length);
			const out = inflateRawCapped(deflateSync(raw), length, overflow, options);
			expect(out.constructor).toBe(Uint8Array);
			expect(out.byteLength).toBe(length);
			expect(out.byteOffset).toBe(0);
			expect(out.buffer.byteLength).toBe(length);
			expect(out).toEqual(raw);
		}
	});

	it('refuses a stream that inflates past the cap', () => {
		const zeros = new Uint8Array(2_000_000);
		const packed = deflateSync(zeros, { level: 9 });
		let caught: unknown;
		try {
			inflateRawCapped(packed, 64, overflow, options);
		} catch (error) {
			caught = error;
		}
		expect(caught).toBeInstanceOf(Overflow);
		expect((caught as Overflow).produced).toBeGreaterThan(64);
		expect(() => inflateRawCapped(packed, 1_999_999, overflow, options)).toThrow(Overflow);
		expect(inflateRawCapped(packed, 2_000_000, overflow, options).byteLength).toBe(2_000_000);
	});

	it('refuses a non-empty stream when the cap is zero', () => {
		expect(() => inflateRawCapped(deflateSync(sample(10)), 0, overflow, options)).toThrow(Overflow);
	});

	it('rejects a truncated stream', () => {
		const packed = deflateSync(sample(100_000));
		expect(() =>
			inflateRawCapped(packed.subarray(0, packed.length >> 1), 100_000, overflow, options),
		).toThrow();
	});
});

describe('inflateSliceBytes', () => {
	it('keeps one slice of a hostile stream within the transient budget', () => {
		const budget = 100 * 1024 * 1024;
		for (const cap of [0, 64, 4096, 1 << 20, 1 << 26]) {
			const step = inflateSliceBytes(cap, budget);
			expect(step).toBeGreaterThanOrEqual(512);
			expect(step * 1032 * 2).toBeLessThanOrEqual(Math.max(budget, 4096 * 1032 * 2));
		}
		// Small entries keep the small slices they always had.
		expect(inflateSliceBytes(64, budget)).toBe(512);
		expect(inflateSliceBytes(16_000, budget)).toBe(4000);
		// A tight budget never drops below 4 KiB slices.
		expect(inflateSliceBytes(1 << 26, 1024)).toBe(4096);
	});
});
