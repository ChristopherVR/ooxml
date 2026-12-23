import { parseDataUrlHeader } from 'ooxml-core/opc';

const RASTER_MIME = /^image\/(?:png|jpe?g|gif|bmp|webp)$/u;

/** The editor's measurable local raster types, regardless of data URL parameters. */
export function pictureRasterDataMime(url: string | undefined): string | undefined {
	const header = parseDataUrlHeader(url);
	return header?.base64 && RASTER_MIME.test(header.mime) ? header.mime : undefined;
}

/** The type of an SVG data URL; `undefined` for any other URL. */
export function pictureSvgDataMime(url: string | undefined): string | undefined {
	const header = parseDataUrlHeader(url);
	return header?.base64 && header.mime === 'image/svg+xml' ? header.mime : undefined;
}
