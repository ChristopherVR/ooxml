import { describe, expect, it } from 'vitest';
import { zlibSync } from 'fflate';
import { opaquePngStream } from '../../drawingml/png-stream';
import { pdfPictureResource } from './pdf-picture-resource';
import { buildVectorPdf, buildVectorPdfChunks, PdfVectorPage } from './pdf-vector';

function crc32(bytes: Uint8Array): number {
	let c = 0xffffffff;
	for (let i = 0; i < bytes.length; i++) {
		c ^= bytes[i]!;
		for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
	}
	return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Uint8Array): Uint8Array {
	const out = new Uint8Array(12 + data.length);
	const view = new DataView(out.buffer);
	view.setUint32(0, data.length);
	for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
	out.set(data, 8);
	view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
	return out;
}

function makePng(
	width: number,
	height: number,
	bitDepth: number,
	colorType: number,
	rawScanlines: Uint8Array,
	palette?: Uint8Array,
): Uint8Array {
	const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
	const ihdr = new Uint8Array(13);
	const view = new DataView(ihdr.buffer);
	view.setUint32(0, width);
	view.setUint32(4, height);
	ihdr[8] = bitDepth;
	ihdr[9] = colorType;
	const chunks = [sig, pngChunk('IHDR', ihdr)];
	if (palette) chunks.push(pngChunk('PLTE', palette));
	chunks.push(pngChunk('IDAT', zlibSync(rawScanlines)));
	chunks.push(pngChunk('IEND', new Uint8Array(0)));
	const total = chunks.reduce((sum, c) => sum + c.length, 0);
	const out = new Uint8Array(total);
	let offset = 0;
	for (const c of chunks) {
		out.set(c, offset);
		offset += c.length;
	}
	return out;
}

describe('PNG passthrough and chunked PDF output (#515)', () => {
	it('passes through large opaque palette PNGs as /Indexed /DeviceRGB with Predictor 15', () => {
		const width = 300;
		const height = 240; // 300 * 240 = 72KB > 64KB threshold
		const raw = new Uint8Array((width + 1) * height);
		const palette = new Uint8Array([255, 0, 0, 0, 255, 0, 0, 0, 255]);
		const png = makePng(width, height, 8, 3, raw, palette);
		const resource = pdfPictureResource(png, { opaquePng: opaquePngStream });
		expect(resource).toBeDefined();
		expect(resource?.filter).toBe('FlateDecode');
		expect(resource?.pngPredictor).toBe(1);
		expect(resource?.bitsPerComponent).toBe(8);
		expect(resource?.palette).toEqual(palette);

		const page = new PdfVectorPage(400, 300);
		page.drawImage(resource!);
		const bytes = buildVectorPdf([page]);
		const text = new TextDecoder('latin1').decode(bytes);
		expect(text).toContain('/ColorSpace [/Indexed /DeviceRGB 2 <ff000000ff000000ff>]');
		expect(text).toContain('/Predictor 15 /Colors 1 /BitsPerComponent 8 /Columns 300');
	});

	it('passes through large 16-bit opaque RGB PNGs with /BitsPerComponent 16', () => {
		const width = 120;
		const height = 100; // (120 * 6 + 1) * 100 = 72.1KB > 64KB
		const raw = new Uint8Array((width * 6 + 1) * height);
		const png = makePng(width, height, 16, 2, raw);
		const resource = pdfPictureResource(png, { opaquePng: opaquePngStream });
		expect(resource).toBeDefined();
		expect(resource?.filter).toBe('FlateDecode');
		expect(resource?.pngPredictor).toBe(3);
		expect(resource?.bitsPerComponent).toBe(16);

		const page = new PdfVectorPage(400, 300);
		page.drawImage(resource!);
		const { chunks, byteLength } = buildVectorPdfChunks([page]);
		const full = buildVectorPdf([page]);
		expect(byteLength).toBe(full.length);
		const joined = new Uint8Array(byteLength);
		let pos = 0;
		for (const c of chunks) {
			joined.set(c, pos);
			pos += c.length;
		}
		expect(joined).toEqual(full);
		const text = new TextDecoder('latin1').decode(full);
		expect(text).toContain('/BitsPerComponent 16');
		expect(text).toContain('/Predictor 15 /Colors 3 /BitsPerComponent 16 /Columns 120');
	});
});
