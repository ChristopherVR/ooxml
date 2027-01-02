// The media parts of new pictures. On its own, so a shared workbook can name one without the editor.
import { rasterImageInfo } from '../drawingml/raster-image';
import type { Workbook } from './model';

/** File extensions for the picture types Excel accepts. */
export const IMAGE_EXTENSIONS: Readonly<Record<string, string>> = {
	'image/png': 'png',
	'image/jpeg': 'jpeg',
	'image/gif': 'gif',
	'image/bmp': 'bmp',
	'image/tiff': 'tiff',
	'image/webp': 'webp',
	'image/svg+xml': 'svg',
	'image/x-emf': 'emf',
	'image/x-wmf': 'wmf',
};

/** The picture types above that every browser paints, which Insert > Pictures offers. */
export const PICTURE_TYPES: readonly string[] = [
	'image/png',
	'image/jpeg',
	'image/gif',
	'image/bmp',
	'image/webp',
];

/** Local files never take a package path from another workbook or from a peer. */
export function newAssetPart(
	workbook: Workbook,
	base: 'embeddings/oleObject' | 'media/model3d',
	extension: string,
): string {
	const taken = new Set(Array.from(workbook.source?.parts.keys() ?? [], (p) => p.toLowerCase()));
	let n = 1;
	while (taken.has(`xl/${base}${n}.${extension}`.toLowerCase())) n++;
	return `xl/${base}${n}.${extension}`;
}

/** A media part name not used by the workbook's package yet (`xl/media/imageN.ext`). */
export function newMediaPart(workbook: Workbook, contentType: string): string {
	const ext =
		contentType === 'image/svg+xml'
			? 'svg'
			: (IMAGE_EXTENSIONS[contentType] ?? contentType.split('/').pop() ?? 'bin');
	const taken = new Set([...(workbook.source?.parts.keys() ?? [])].map((p) => p.toLowerCase()));
	for (const sheet of workbook.sheets)
		for (const d of sheet.drawings) if (d.kind === 'image') taken.add(d.partName.toLowerCase());
	for (let n = 1; ; n++) {
		const name = `xl/media/image${n}.${ext}`;
		if (!taken.has(name)) return name;
	}
}

/** The largest in-cell picture a collaboration room carries (`xlsx/collab`): 4 MiB. */
export const MAX_SHARED_CELL_PICTURE_BYTES = 4 * 1024 * 1024;

/**
 * Whether a shared workbook can carry a picture to collaborators: a PNG, JPEG or GIF the raster
 * check accepts, of the type it claims, at most `MAX_SHARED_CELL_PICTURE_BYTES`. Any other picture
 * stays on the device that inserted it. The collaboration mapping and the editor's notice both use it.
 */
export function sharedPictureAccepted(bytes: Uint8Array, contentType: string): boolean {
	return (
		bytes.length <= MAX_SHARED_CELL_PICTURE_BYTES &&
		rasterImageInfo(bytes)?.mimeType === contentType
	);
}
