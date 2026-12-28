import { inspectBmp } from '../../drawingml/bmp-inspection';
import { dibToBmp } from '../../drawingml/dib-to-bmp';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { rtfBinaryData, type RtfGroup } from './rtf-syntax';

/** RTF stores a Windows bitmap without its file header. Both Word and mail need a complete file. */
export function rtfPictureData(group: RtfGroup, limit: number): Uint8Array | undefined {
	const data = rtfBinaryData(group, limit);
	if (!data || !group.items.some((item) => item.kind === 'control' && item.word === 'dibitmap'))
		return data;
	if (data.length + 14 > Math.min(limit, RASTER_IMAGE_LIMITS.maxImageBytes)) return;
	const bmp = dibToBmp(data);
	if (!bmp) return;
	try {
		inspectBmp(new DataView(bmp.buffer, bmp.byteOffset, bmp.byteLength), RASTER_IMAGE_LIMITS);
		return bmp;
	} catch {
		return;
	}
}
