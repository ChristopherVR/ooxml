import { unzlibSync } from 'fflate';
import { adler32 } from '../digest/adler32';
import { pngChunks, pngImageData } from './raster-decode';
import type { RasterImageInfo } from './raster-image';

/**
 * A checked PNG datastream that can be copied into PDF as 8-bit Predictor 15 samples.
 * Inflate once into a bounded buffer to verify the byte count, Adler-32, and row filters.
 */
export function opaquePngStream(
	bytes: Uint8Array,
	info: RasterImageInfo,
): { data: Uint8Array; channels: 1 | 3 } | undefined {
	if (info.mimeType !== 'image/png' || bytes[24] !== 8 || bytes[28] !== 0) return undefined;
	const channels = bytes[25] === 0 ? 1 : bytes[25] === 2 ? 3 : undefined;
	if (!channels) return undefined;
	const pitch = info.pixelWidth * channels + 1;
	const size = pitch * info.pixelHeight;
	// Small icons have little to gain from the extra validation pass.
	if (size < 64 * 1024 || size > 128 * 1024 * 1024) return undefined;
	const parts = pngChunks(bytes);
	if (parts.some(({ type }) => type === 'tRNS')) return undefined;
	const data = pngImageData(parts);
	if (data.length < 6) return undefined;
	try {
		const raw = unzlibSync(data, { out: new Uint8Array(size + 1) });
		const checksum = new DataView(data.buffer, data.byteOffset + data.length - 4, 4).getUint32(0);
		if (raw.length !== size || adler32(raw) !== checksum) return undefined;
		for (let offset = 0; offset < size; offset += pitch) if (raw[offset]! > 4) return undefined;
		return { data, channels };
	} catch {
		return undefined;
	}
}
