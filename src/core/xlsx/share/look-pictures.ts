// The background picture of a sheet and the pictures of its header and footer in a shared workbook:
// each names its bytes, which travel once in `xlsx:media` like those of any other picture and under
// the same rules, so one of a format a room does not carry stays with its peer. The part names and
// the VML of headers and footers belong to the package of the peer that has them.
import type { HeaderFooterImage, Worksheet } from '../model';
import { hasOnly, isNumber, isRecord } from './checks';
import type { LookItem } from './look';
import type { ShapeCodecs } from './shape-node';
import { isXmlText } from './shape-grammar';

export type LookMedia = Pick<ShapeCodecs, 'hashOfPart' | 'partOfHash'>;

export const backgroundItem = (sheet: Worksheet, media: LookMedia): LookItem => ({
	optional: true,
	field: 'picture',
	read: () => {
		const picture = sheet.backgroundPicture;
		const h = picture && media.hashOfPart(picture.partName, picture.contentType);
		return h && { h };
	},
	put: (raw) => {
		const picture = isRecord(raw) ? media.partOfHash(raw.h) : undefined;
		if (raw !== undefined && !picture) return false;
		sheet.preserved.delete('picture');
		if (picture) sheet.backgroundPicture = picture;
		else delete sheet.backgroundPicture;
		return true;
	},
});

/** The place of a picture: left, centre or right, header or footer, first or even pages. */
const PLACE = /^[LCR][HF](?:FIRST|EVEN)?$/;
/** Points; more than a page can be. */
const isLength = (v: unknown): v is number => isNumber(v, 0, 20_000);

type Images = Record<string, HeaderFooterImage>;

function encodeImages(images: Images, media: LookMedia): Record<string, unknown> | undefined {
	const out: Record<string, unknown> = {};
	for (const place of Object.keys(images).sort()) {
		const { partName, contentType, widthPt, heightPt, title } = images[place]!;
		const h = PLACE.test(place) && media.hashOfPart(partName, contentType);
		if (!h || !isLength(widthPt) || !isLength(heightPt)) continue;
		out[place] = {
			h,
			w: widthPt,
			t: heightPt,
			...(title && isXmlText(title, 255) && { n: title }),
		};
	}
	return Object.keys(out).length ? out : undefined;
}

function decodeImages(raw: unknown, media: LookMedia): Images | undefined {
	if (!isRecord(raw)) return undefined;
	const out: Images = {};
	for (const [place, value] of Object.entries(raw)) {
		if (!PLACE.test(place) || !isRecord(value)) return undefined;
		const { h, w, t, n } = value;
		const fields = {
			h: () => true,
			w: isLength,
			t: isLength,
			n: (v: unknown) => isXmlText(v, 255),
		};
		const part = hasOnly(value, fields) && media.partOfHash(h);
		if (!part || !isLength(w) || !isLength(t)) return undefined;
		out[place] = {
			...part,
			widthPt: w,
			heightPt: t,
			...(n !== undefined && { title: n as string }),
		};
	}
	return out;
}

export const headerPicturesItem = (sheet: Worksheet, media: LookMedia): LookItem => ({
	optional: true,
	field: 'picture',
	read: () => sheet.headerFooterImages && encodeImages(sheet.headerFooterImages, media),
	put: (raw) => {
		const images = raw === undefined ? {} : decodeImages(raw, media);
		if (!images) return false;
		// The drawing as read shows what was there before (`write/header-pictures.ts`).
		sheet.preserved.delete('legacyDrawingHF');
		if (Object.keys(images).length) sheet.headerFooterImages = images;
		else delete sheet.headerFooterImages;
		return true;
	},
});
