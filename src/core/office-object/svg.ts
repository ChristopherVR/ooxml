import { encodeBase64 } from '../digest/base64';
import { escapeSvg } from '../xlsx/layout/svg-escape';

/** A picture of an object's content, at the size Office gives a new object of it. */
export interface OfficeObjectPicture {
	/** A complete SVG document that refers to no address outside itself. */
	svg: string;
	widthPx: number;
	heightPx: number;
	/** Content the slide preview left out or drew approximately. */
	warnings?: string[];
}

export { escapeSvg };

/** A coordinate as SVG writes it; anything that is no number becomes 0. */
export const px = (value: number): string =>
	Number.isFinite(value) ? String(Math.round(value * 100) / 100) : '0';

/** Pictures an SVG shown as an image can draw, by what the bytes say they are. */
export function rasterType(bytes: Uint8Array): string | undefined {
	const [a, b, c, d] = bytes;
	if (a === 0x89 && b === 0x50 && c === 0x4e && d === 0x47) return 'image/png';
	if (a === 0xff && b === 0xd8) return 'image/jpeg';
	if (a === 0x47 && b === 0x49 && c === 0x46) return 'image/gif';
	if (a === 0x42 && b === 0x4d) return 'image/bmp';
	if (a === 0x52 && b === 0x49 && c === 0x46 && d === 0x46 && bytes[8] === 0x57)
		return 'image/webp';
	return undefined;
}

/** The most picture bytes one preview takes in; later pictures are drawn as empty frames. */
export const MAX_PICTURE_BYTES = 16 * 1024 * 1024;

/** Reads package pictures as data URLs, up to the bytes one preview may hold. */
export function pictureUrls(
	read: (partName: string) => Uint8Array | undefined,
): (partName: string) => string | undefined {
	const urls = new Map<string, string | undefined>();
	let left = MAX_PICTURE_BYTES;
	return (partName) => {
		if (urls.has(partName)) return urls.get(partName);
		const bytes = read(partName);
		const type = bytes && bytes.length <= left ? rasterType(bytes) : undefined;
		if (bytes && type) left -= bytes.length;
		const url = bytes && type ? `data:${type};base64,${encodeBase64(bytes)}` : undefined;
		urls.set(partName, url);
		return url;
	};
}

/** The part of a picture its box shows, as fractions cut from each side. */
export interface PictureCrop {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

/** One picture in its box, or an empty frame where the picture cannot be drawn. */
export function imageSvg(
	url: string | undefined,
	box: { x: number; y: number; w: number; h: number },
	crop?: PictureCrop,
): string {
	const frame = `x="${px(box.x)}" y="${px(box.y)}" width="${px(box.w)}" height="${px(box.h)}"`;
	if (!url) return `<rect ${frame} fill="#f2f2f2" stroke="#bfbfbf"/>`;
	const across = crop ? 1 - crop.left - crop.right : 1;
	const down = crop ? 1 - crop.top - crop.bottom : 1;
	if (!crop || across <= 0 || down <= 0)
		return `<image ${frame} preserveAspectRatio="none" href="${escapeSvg(url)}"/>`;
	const w = box.w / across;
	const h = box.h / down;
	return (
		`<svg ${frame}><image x="${px(-crop.left * w)}" y="${px(-crop.top * h)}" width="${px(w)}" ` +
		`height="${px(h)}" preserveAspectRatio="none" href="${escapeSvg(url)}"/></svg>`
	);
}

/** A finished SVG drawing placed in another one: its root element takes the place and size. */
export function nestedSvg(
	svg: string,
	box: { x: number; y: number; w: number; h: number },
): string {
	const start = svg.indexOf('<svg');
	const end = svg.indexOf('>', start);
	if (start < 0 || end < 0) return '';
	const root = svg.slice(start, end).replace(/\s(?:x|y|width|height)="[^"]*"/g, '');
	const place = `x="${px(box.x)}" y="${px(box.y)}" width="${px(box.w)}" height="${px(box.h)}"`;
	return `<svg ${place} overflow="visible"${root.slice(4)}${svg.slice(end)}`;
}

/** Characters XML has no form for. A cell can hold them, and a file with one cannot be drawn. */
// eslint-disable-next-line no-control-regex
const NOT_XML = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g;

/** The SVG document around `content`, showing the part of it that starts at `x`, `y`. */
export function svgDocument(
	content: string,
	area: { x: number; y: number; w: number; h: number },
	background = '#ffffff',
): OfficeObjectPicture {
	const w = Math.max(1, Math.round(area.w));
	const h = Math.max(1, Math.round(area.h));
	const view = `${px(area.x)} ${px(area.y)} ${w} ${h}`;
	return {
		svg:
			`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="${view}">` +
			`<rect x="${px(area.x)}" y="${px(area.y)}" width="${w}" height="${h}" fill="${escapeSvg(background)}"/>` +
			`${content.replace(NOT_XML, '')}</svg>`,
		widthPx: w,
		heightPx: h,
	};
}
