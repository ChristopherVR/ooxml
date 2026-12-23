import type JSZip from 'jszip';
import type { PptxSlide, XmlObject } from '../../types';
import { isSharedSlide } from '../../utils/shared-model';
import { isSameRelationshipType } from '../builders/PptxSlideRelationshipRegistry';
import type { AuthoredSlideBackground } from './authored-slide-background';

// Encoded once per part object. Writing new bytes to a path replaces the object, so a
// replaced part is never compared with the encoding of its old bytes.
const encodedParts = new WeakMap<JSZip.JSZipObject, Promise<string>>();

/**
 * The background a slide writer should save. A room can name an unedited picture by its
 * package path instead of carrying a URL, so it is resolved to this handler's own image here.
 * Only room slides use that form: on a slide loaded by this handler, a path without an image
 * is a background someone removed. A path of another package names no part here, whatever this
 * package has under that name: `isOwnPath` says so for a slide this handler has no record of.
 */
export async function slideWithPackageBackground(
	slide: PptxSlide,
	origin: AuthoredSlideBackground | undefined,
	loadImage: (path: string) => Promise<string | undefined>,
	isOwnPath: () => boolean,
): Promise<PptxSlide> {
	const path = slide.backgroundImagePath;
	if (slide.backgroundImage || !path || !isSharedSlide(slide)) return slide;
	const loaded = origin?.imagePath === path;
	if (!loaded && !isOwnPath()) return slide;
	const image = loaded ? origin.image : await loadImage(path);
	return image ? { ...slide, backgroundImage: image } : slide;
}

/**
 * The loaded background record to compare with, treating inline room data as unchanged when
 * it holds exactly the original part's bytes. Each original part is encoded at most once.
 */
export async function originWithInlineBackground(
	zip: JSZip,
	origin: AuthoredSlideBackground | undefined,
	image: string | undefined,
): Promise<AuthoredSlideBackground | undefined> {
	const part = origin?.imagePath ? zip.file(origin.imagePath) : null;
	if (
		!origin ||
		!part ||
		!image ||
		origin.image === image ||
		!image.startsWith('data:image/') ||
		!image.includes(';base64,')
	)
		return origin;
	let encoded = encodedParts.get(part);
	if (!encoded) {
		encoded = part.async('base64');
		encodedParts.set(part, encoded);
	}
	const original = await encoded.catch(() => undefined);
	return original === image.slice(image.indexOf(',') + 1) ? { ...origin, image } : origin;
}

/**
 * The record with the colour of the slide where the layout has none under its picture or gradient.
 * A slide keeps the colour it had before it was given such a layout, and nothing of it shows.
 */
export function originUnderPaint(
	origin: AuthoredSlideBackground | undefined,
	color: string | undefined,
): AuthoredSlideBackground | undefined {
	return origin && !origin.authored && !origin.color && (origin.image || origin.gradient)
		? { ...origin, color }
		: origin;
}

/**
 * Whether the picture a background fill embeds or links is one of `relationships`. The id alone
 * does not say so: in a slide copied without its relationships, it can name the layout.
 */
export function ownsBlipPicture(
	props: XmlObject,
	relationships: readonly XmlObject[],
	imageType: string,
): boolean {
	const blip = (props['a:blipFill'] as XmlObject | undefined)?.['a:blip'] as XmlObject | undefined;
	const ids = [blip?.['@_r:embed'], blip?.['@_r:link']].filter(
		(id) => id !== undefined && id !== '',
	);
	return ids.every((id) =>
		relationships.some(
			(rel) => rel['@_Id'] === id && isSameRelationshipType(rel['@_Type'], imageType),
		),
	);
}
