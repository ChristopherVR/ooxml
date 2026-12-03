import { describe, expect, it } from 'vitest';
import { estimateIsoBmffDurationMs } from './duration-isobmff';

function u32be(v: number): number[] {
	return [(v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >> 8) & 0xff, v & 0xff];
}

function ascii(s: string): number[] {
	return Array.from(s).map((c) => c.charCodeAt(0));
}

describe('estimateIsoBmffDurationMs', () => {
	function box(type: string, content: number[]): number[] {
		const size = 8 + content.length;
		return [...u32be(size), ...ascii(type), ...content];
	}

	it('reads an mvhd version-0 duration/timescale', () => {
		const mvhd = box('mvhd', [
			0,
			0,
			0,
			0, // version + flags
			...u32be(0), // creation time
			...u32be(0), // modification time
			...u32be(1000), // timescale
			...u32be(5000), // duration
		]);
		const moov = box('moov', mvhd);
		const ftyp = box('ftyp', [...ascii('isom'), ...u32be(0), ...ascii('isom')]);
		const file = new Uint8Array([...ftyp, ...moov]);
		expect(estimateIsoBmffDurationMs(file)).toBeCloseTo(5000, 3);
	});

	it('reads an mvhd version-1 (64-bit) duration', () => {
		const durationHi = 0;
		const durationLo = 7000;
		const mvhd = box('mvhd', [
			1,
			0,
			0,
			0,
			...u32be(0),
			...u32be(0),
			...u32be(0),
			...u32be(0), // 64-bit creation/modification
			...u32be(1000), // timescale
			...u32be(durationHi),
			...u32be(durationLo),
		]);
		const moov = box('moov', mvhd);
		const ftyp = box('ftyp', [...ascii('isom'), ...u32be(0)]);
		const file = new Uint8Array([...ftyp, ...moov]);
		expect(estimateIsoBmffDurationMs(file)).toBeCloseTo(7000, 3);
	});

	it('returns undefined for non-ISOBMFF bytes', () => {
		expect(estimateIsoBmffDurationMs(new Uint8Array(20))).toBeUndefined();
	});
});
