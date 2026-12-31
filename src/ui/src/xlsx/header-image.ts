// Header and footer pictures for the print preview and Page Layout view: the image bytes of the
// workbook source as a data URL (the print preview is an HTML string, so object URLs would not
// outlive it), sized from the VML shape in points.
import { browserDrawablePicture } from 'ooxml-core/drawingml';
import type { HeaderFooterImage, Workbook } from 'ooxml-core/xlsx';

const urls = new WeakMap<Uint8Array, string>();
/** The PNG of a picture browsers do not draw (a TIFF), as a data URL once it is made. */
const later = new WeakMap<Uint8Array, Promise<string>>();

function dataUrl(bytes: Uint8Array, type: string): string {
	let binary = '';
	for (let i = 0; i < bytes.length; i += 0x8000)
		binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
	return `data:${type};base64,${btoa(binary)}`;
}

/** `data:` URL of the image part, or undefined when the source no longer holds it. */
export function headerFooterImageUrl(
	workbook: Workbook,
	image: HeaderFooterImage,
): string | undefined {
	return workbookImageUrl(workbook, image);
}

/**
 * Produces an image URL from embedded media bytes. A TIFF, which browsers do not draw, has none
 * until a PNG of it is ready: `workbookImageLater` gives that one.
 */
export function workbookImageUrl(
	workbook: Workbook,
	image: Pick<HeaderFooterImage, 'partName' | 'contentType'>,
): string | undefined {
	if (!/^image\/[a-z0-9+.-]+$/i.test(image.contentType)) return undefined;
	const bytes = workbook.source?.parts.get(image.partName);
	if (!bytes) return undefined;
	const cached = urls.get(bytes);
	if (cached) return cached;
	if (workbookImageLater(workbook, image)) return undefined;
	const url = dataUrl(bytes, image.contentType);
	urls.set(bytes, url);
	return url;
}

/**
 * For a picture `workbookImageUrl` has no URL for yet (a TIFF), the URL it will have: a PNG of
 * the picture, or the picture itself when it cannot be converted (Safari draws some TIFF).
 * `undefined` for any other picture.
 */
export function workbookImageLater(
	workbook: Workbook,
	image: Pick<HeaderFooterImage, 'partName' | 'contentType'>,
): Promise<string> | undefined {
	if (!/^image\/[a-z0-9+.-]+$/i.test(image.contentType)) return undefined;
	const bytes = workbook.source?.parts.get(image.partName);
	if (!bytes || urls.has(bytes)) return undefined;
	let pending = later.get(bytes);
	if (!pending) {
		const drawable = browserDrawablePicture(bytes);
		if (!drawable) return undefined;
		pending = drawable.then((png) => {
			const url = png ? dataUrl(png, 'image/png') : dataUrl(bytes, image.contentType);
			urls.set(bytes, url);
			return url;
		});
		later.set(bytes, pending);
	}
	return pending;
}

/**
 * Waits until every header and footer picture of a sheet has its URL, for a page built once as
 * HTML (printing, Print Preview), which cannot take a picture's URL later. True when one had to
 * wait (a TIFF), so a page built before is out of date.
 */
export async function headerFooterImagesReady(
	workbook: Workbook,
	sheetIndex: number,
): Promise<boolean> {
	const images = Object.values(workbook.sheets[sheetIndex]?.headerFooterImages ?? {});
	const waits = images.flatMap((image) => (image && workbookImageLater(workbook, image)) || []);
	await Promise.all(waits);
	return waits.length > 0;
}

/** CSS pixel size of a header picture at the page scale (96 dpi, so 4/3 pixel per point). */
export function headerFooterImageSize(
	image: HeaderFooterImage,
	scale: number,
): { width: number; height: number } {
	return { width: (image.widthPt * 96 * scale) / 72, height: (image.heightPt * 96 * scale) / 72 };
}
