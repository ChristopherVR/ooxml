/**
 * Synchronous zlib (RFC 1950) compression for picture data.
 *
 * @module deflate-encode
 */
import { zlibSync } from 'fflate';

/** `data` as a zlib stream, as PNG's `IDAT` holds it. */
export function zlibDeflate(data: Uint8Array): Uint8Array {
	return zlibSync(data);
}
