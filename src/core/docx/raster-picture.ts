import { decodeBase64 } from '../digest/base64';
import {
	MAX_PICTURE_EDIT_BYTES,
	readPictureRasterHeader,
} from '../drawingml/picture-raster-header';

/** Only the supplied image bytes participate. Paths and URLs are never dereferenced. */
export function readSuppliedPicture(source: string, fallback?: Uint8Array) {
	const inline = /^data:image\/(png|jpeg);base64,/i.exec(source);
	let bytes: Uint8Array | undefined;
	if (inline && source.length <= MAX_PICTURE_EDIT_BYTES * 2)
		bytes = decodeBase64(source.slice(inline[0].length));
	else if (/^(?:file:|cid:|blob:|[^:/\\]+(?:_files|\.files)\/)/i.test(source)) bytes = fallback;
	if (!bytes?.length || bytes.length > MAX_PICTURE_EDIT_BYTES) return;
	const data = new Uint8Array(bytes);
	const header = readPictureRasterHeader(data.buffer);
	if (!header || (inline && header.type !== `image/${inline[1]!.toLowerCase()}`)) return;
	return { ...header, bytes: data };
}
