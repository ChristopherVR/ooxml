import { describe, expect, it } from 'vitest';
import { estimateMp3DurationMs } from './duration-mp3';

function bytesOf(...groups: (number[] | Uint8Array)[]): Uint8Array {
	const parts = groups.map((g) => (g instanceof Uint8Array ? g : new Uint8Array(g)));
	const total = parts.reduce((s, p) => s + p.length, 0);
	const out = new Uint8Array(total);
	let off = 0;
	for (const p of parts) {
		out.set(p, off);
		off += p.length;
	}
	return out;
}

function u32be(v: number): number[] {
	return [(v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >> 8) & 0xff, v & 0xff];
}

function ascii(s: string): number[] {
	return Array.from(s).map((c) => c.charCodeAt(0));
}

describe('estimateMp3DurationMs', () => {
	// MPEG1 Layer III, 128kbps, 44100Hz, stereo, no CRC: FF FB 90 00.
	const FRAME_HEADER = [0xff, 0xfb, 0x90, 0x00];

	it('estimates CBR duration from bitrate and remaining bytes', () => {
		// 128kbps = 16000 bytes/sec; 16000 audio bytes (incl. header) = 1000ms.
		const audio = bytesOf(FRAME_HEADER, new Uint8Array(16000 - FRAME_HEADER.length));
		expect(estimateMp3DurationMs(audio)).toBeCloseTo(1000, 0);
	});

	it('uses an exact Xing frame count when present', () => {
		const xingTag = bytesOf(
			ascii('Xing'),
			u32be(0x00000001), // flags: frame count present
			u32be(100), // frame count
		);
		const sideInfo = new Uint8Array(32); // stereo MPEG1 side info size
		const mp3 = bytesOf(FRAME_HEADER, sideInfo, xingTag);
		// 100 frames * 1152 samples/frame / 44100 Hz * 1000.
		expect(estimateMp3DurationMs(mp3)).toBeCloseTo(((100 * 1152) / 44100) * 1000, 3);
	});

	it('skips a leading ID3v2 tag', () => {
		const id3 = bytesOf(ascii('ID3'), [4, 0, 0], [0, 0, 0, 10], new Uint8Array(10));
		const audio = bytesOf(FRAME_HEADER, new Uint8Array(16000 - FRAME_HEADER.length));
		expect(estimateMp3DurationMs(bytesOf(id3, audio))).toBeCloseTo(1000, 0);
	});

	it('returns undefined when no frame sync is found', () => {
		expect(estimateMp3DurationMs(new Uint8Array(20))).toBeUndefined();
	});
});
