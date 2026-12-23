// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The tile of a VML picture fill (`v:fill type="tile"`). Without a `size` the tile is the picture's
// own, one CSS pixel for each of its pixels, so the pixel size of a tiled picture is read before
// the story that names it is parsed.
import type JSZip from 'jszip';
import { declaredEntrySize } from '../opc/zip-limits';
import { jpegHeader, MAX_PICTURE_EDIT_BYTES } from '../drawingml/jpeg-header';
import type { DrawingContext } from './drawing';
import { vmlFraction } from './picture-watermark';
import { pictureTile } from './shape-limits';
import type { PictureTile } from './shape-model';
import { vmlLengthPx } from './vml-placement';
import { resolveInternalTarget } from './package-parts';
import type { XmlElement } from './xml';

/** The tiled pictures of a document whose size is read; the rest keep their shape's fill colour. */
export const MAX_TILED_PICTURES = 64;
/** Longer than any `v:fill` tag a producer writes. */
const MAX_TAG = 4096;

interface PixelSize {
	width: number;
	height: number;
}

/** The pixel size a PNG, GIF or JPEG header gives. */
export function pictureHeaderSize(input: Uint8Array): PixelSize | undefined {
	if (input.byteLength < 24) return undefined;
	const bytes = new DataView(input.buffer, input.byteOffset, input.byteLength);
	const size =
		bytes.getUint32(0) === 0x89504e47
			? { width: bytes.getUint32(16), height: bytes.getUint32(20) }
			: bytes.getUint32(0) === 0x47494638
				? { width: bytes.getUint16(6, true), height: bytes.getUint16(8, true) }
				: bytes.getUint16(0) === 0xffd8
					? jpegHeader(bytes)
					: undefined;
	return size?.width && size.height ? { width: size.width, height: size.height } : undefined;
}

/** The relationship ids of the tiled fills in a story's XML. */
function tiledPictureIds(xml: string): Set<string> {
	const ids = new Set<string>();
	for (let at = xml.indexOf(':fill '); at >= 0; at = xml.indexOf(':fill ', at + 1)) {
		const start = xml.slice(at, at + MAX_TAG);
		const end = start.indexOf('>');
		const tag = end < 0 ? '' : start.slice(0, end);
		if (!/\stype=["']tile["']/u.test(tag)) continue;
		const id = /\s[\w-]{1,32}:(?:id|relid)=["']([^"']{1,256})["']/u.exec(tag)?.[1];
		if (id) ids.add(id);
	}
	return ids;
}

/** Reads the size of each picture the story tiles into the sizes its document's stories share. */
export async function readTiledPictureSizes(
	zip: JSZip,
	xml: string | undefined,
	context: DrawingContext | undefined,
): Promise<void> {
	const sizes = context?.pictureSizes;
	if (!xml || !sizes) return;
	for (const id of tiledPictureIds(xml)) {
		const rel = context.rels.get(id);
		if (!rel || rel.mode === 'External') continue;
		const part = resolveInternalTarget(rel.target);
		const file = context.mediaParts.has(part) && !sizes.has(part) ? zip.file(part) : null;
		if (!file || declaredEntrySize(file) > MAX_PICTURE_EDIT_BYTES) continue;
		if (sizes.size >= MAX_TILED_PICTURES) return;
		const bytes = await file.async('uint8array').catch(() => undefined);
		sizes.set(part, bytes && pictureHeaderSize(bytes));
	}
}

/**
 * Where a tiled fill starts and how large its tiles are: `size`, else the picture's own, with the
 * point `origin` of a tile (a fraction of it) at the point `position` of the shape's box.
 */
export function vmlPictureTile(
	fill: XmlElement,
	own: PixelSize | undefined,
	box: { widthPx: number; heightPx: number },
): PictureTile | undefined {
	const pair = (name: string) => (fill.getAttribute(name) ?? '').split(',', 2);
	const [width, height] = pair('size').map((value) => vmlLengthPx(value));
	const widthPx = width || own?.width;
	const heightPx = height || own?.height;
	if (!widthPx || !heightPx) return undefined;
	const share = (name: string, axis: 0 | 1) => vmlFraction(pair(name)[axis] ?? null) ?? 0;
	return pictureTile({
		widthPx,
		heightPx,
		xPx: share('position', 0) * box.widthPx - share('origin', 0) * widthPx,
		yPx: share('position', 1) * box.heightPx - share('origin', 1) * heightPx,
	});
}
