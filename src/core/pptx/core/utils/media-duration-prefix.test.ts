import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { readZipEntryPrefix } from '../../../opc/zip-entry-prefix';
import { estimateMediaDurationMs } from './media-duration';
import { estimateMediaDurationFromPrefix } from '../../../opc/media/duration-prefix';

function u32be(value: number): number[] {
	return [(value >>> 24) & 0xff, (value >>> 16) & 0xff, (value >> 8) & 0xff, value & 0xff];
}
function ascii(text: string): number[] {
	return Array.from(text).map((c) => c.charCodeAt(0));
}
function box(type: string, content: ArrayLike<number>): Uint8Array {
	return Uint8Array.from([...u32be(8 + content.length), ...ascii(type), ...Array.from(content)]);
}
function join(...parts: Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
	let offset = 0;
	for (const part of parts) {
		out.set(part, offset);
		offset += part.length;
	}
	return out;
}
/** Deterministic noise, so a deflated copy of the part is not tiny. */
function noise(length: number, seed = 1): Uint8Array {
	const out = new Uint8Array(length);
	let state = seed;
	for (let index = 0; index < length; index++) {
		state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
		out[index] = state >>> 24;
	}
	return out;
}

const MP3_FRAME = [0xff, 0xfb, 0x90, 0x00]; // MPEG 1 Layer III, 128 kbps, 44.1 kHz, stereo

function cbrMp3(length: number): Uint8Array {
	const audio = noise(length - MP3_FRAME.length);
	for (let index = 0; index < audio.length; index++) {
		if (audio[index] === 0xff) audio[index] = 0x7f; // no accidental frame syncs
	}
	return join(Uint8Array.from(MP3_FRAME), audio);
}

function xingMp3(length: number): Uint8Array {
	const header = Uint8Array.from([
		...MP3_FRAME,
		...new Array(32).fill(0),
		...ascii('Xing'),
		...u32be(1),
		...u32be(4000),
	]);
	return join(header, new Uint8Array(length - header.length));
}

function mvhd(timescale: number, duration: number): Uint8Array {
	return box('mvhd', [
		0,
		0,
		0,
		0,
		...u32be(0),
		...u32be(0),
		...u32be(timescale),
		...u32be(duration),
	]);
}
const ftyp = box('ftyp', [...ascii('isom'), ...u32be(0), ...ascii('isom')]);

/** What a reader over `bytes` reports, and how much of it was asked for. */
function reader(bytes: Uint8Array) {
	const asked: number[] = [];
	return {
		asked,
		read: async (count: number) => {
			asked.push(count);
			return bytes.slice(0, count);
		},
	};
}

async function fromPrefix(bytes: Uint8Array) {
	const source = reader(bytes);
	return {
		value: await estimateMediaDurationFromPrefix(bytes.length, source.read),
		asked: source.asked,
	};
}

describe('estimateMediaDurationFromPrefix', () => {
	it('matches the whole-file duration of a CBR MP3 without reading it all', async () => {
		const mp3 = cbrMp3(2_000_000);
		const { value, asked } = await fromPrefix(mp3);
		expect(value).toBe(estimateMediaDurationMs(mp3));
		expect(Math.max(...asked)).toBeLessThan(100_000);
	});

	it('matches an MP3 behind a large ID3v2 tag', async () => {
		const tagSize = 12_000;
		const mp3 = join(
			Uint8Array.from([...ascii('ID3'), 4, 0, 0, 0, 0, (tagSize >> 7) & 0x7f, tagSize & 0x7f]),
			new Uint8Array(tagSize),
			cbrMp3(900_000),
		);
		const { value } = await fromPrefix(mp3);
		expect(value).toBe(estimateMediaDurationMs(mp3));
	});

	it('reads an exact Xing frame count', async () => {
		const mp3 = xingMp3(1_000_000);
		const { value } = await fromPrefix(mp3);
		expect(value).toBe(estimateMediaDurationMs(mp3));
		expect(value).toBeCloseTo(((4000 * 1152) / 44100) * 1000, 3);
	});

	it('reads an MP4 whose moov precedes the media data', async () => {
		const mp4 = join(ftyp, box('moov', mvhd(1000, 61_000)), box('mdat', noise(3_000_000)));
		const { value, asked } = await fromPrefix(mp4);
		expect(value).toBe(estimateMediaDurationMs(mp4));
		expect(value).toBeCloseTo(61_000, 3);
		expect(Math.max(...asked)).toBeLessThan(100_000);
	});

	it('asks for more when moov is larger than the first read', async () => {
		const big = box('moov', join(mvhd(600, 60_000), box('free', noise(100_000))));
		const mp4 = join(ftyp, big, box('mdat', noise(1_000_000)));
		const { value, asked } = await fromPrefix(mp4);
		expect(value).toBe(estimateMediaDurationMs(mp4));
		expect(asked.length).toBeGreaterThan(1);
	});

	it('defers a moov after the media data without inflating it twice', async () => {
		const mp4 = join(ftyp, box('mdat', noise(5_000_000)), box('moov', mvhd(1000, 9000)));
		const { value, asked } = await fromPrefix(mp4);
		expect(value).toBeNull();
		expect(Math.max(...asked)).toBeLessThanOrEqual(2 * 1024 * 1024);
		expect(asked.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(mp4.length);
	});

	it.each([
		[
			'an MP4 with moov after the media data',
			join(ftyp, box('mdat', noise(9_000_000)), box('moov', mvhd(1000, 9000))),
		],
		[
			'a WAV',
			join(Uint8Array.from([...ascii('RIFF'), 0, 0, 0, 0, ...ascii('WAVE')]), noise(900_000)),
		],
		['an unknown format', noise(900_000)],
		['a small part', cbrMp3(100_000)],
	])('defers %s to the whole-file reader', async (_name, bytes) => {
		expect((await fromPrefix(bytes)).value).toBeNull();
	});

	it('defers when no MP3 frame is near the start', async () => {
		const mp3 = join(Uint8Array.from([0xff, 0xe0, 0, 0]), new Uint8Array(900_000));
		expect((await fromPrefix(mp3)).value).toBeNull();
	});

	it('defers when the archive size claims more than the entry holds', async () => {
		const mp3 = cbrMp3(900_000);
		const value = await estimateMediaDurationFromPrefix(5_000_000, async (count) =>
			mp3.slice(0, Math.min(count, 10)),
		);
		expect(value).toBeNull();
	});
});

interface Streaming {
	internalStream: (type: string) => { on(event: string, fn: (chunk: Uint8Array) => void): unknown };
}

describe('readZipEntryPrefix', () => {
	it('returns the first bytes of a deflated entry and stops inflating', async () => {
		const content = cbrMp3(3_000_000);
		const zip = new JSZip().file('ppt/media/media1.mp3', content, {
			compression: 'DEFLATE',
		});
		const loaded = await JSZip.loadAsync(await zip.generateAsync({ type: 'uint8array' }));
		const file = loaded.file('ppt/media/media1.mp3')!;
		let emitted = 0;
		const original = (file as unknown as Streaming).internalStream.bind(file);
		(file as unknown as Streaming).internalStream = (type: string) => {
			const stream = original(type);
			stream.on('data', (chunk: Uint8Array) => {
				emitted += chunk.length;
			});
			return stream;
		};
		const prefix = await readZipEntryPrefix(file, 70_000);
		expect(prefix.length).toBe(70_000);
		// Inflation paused near the requested size, far below the 3 MB entry.
		expect(emitted).toBeLessThan(600_000);
		(file as unknown as Streaming).internalStream = original;
		expect(Array.from(prefix.subarray(0, 4))).toEqual(MP3_FRAME);
		expect(prefix).toEqual(content.subarray(0, 70_000));
		// Asking for more than the entry holds returns all of it.
		const small = await readZipEntryPrefix(loaded.file('ppt/media/media1.mp3')!, 10_000_000);
		expect(small.length).toBe(content.length);
	});
});
