import { inspectBmp } from '../../drawingml/bmp-inspection';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';

/** Whether a bitmap taken from RTF is whole and within the raster limits. */
export function isReadableBmp(bmp: Uint8Array): boolean {
	if (bmp.length > RASTER_IMAGE_LIMITS.maxImageBytes) return false;
	try {
		inspectBmp(new DataView(bmp.buffer, bmp.byteOffset, bmp.byteLength), RASTER_IMAGE_LIMITS);
		return true;
	} catch {
		return false;
	}
}
