// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The parts of a picture's look PDF export bakes into samples (recolouring, soft edges and the
// reflection) and paints around the picture (glow and reflection under it, border over it), in the
// picture's rotated and flipped space.
import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { PictureLook } from '../picture-look';
import {
	paintPictureGlow,
	paintPictureInnerShadow,
	paintPictureOutline,
	paintPictureReflection,
	rawPictureSamples,
	recolorSamples,
	reflectionSamples,
	softEdgeSamples,
} from './pdf-picture-look';
import type { DocxPdfPicture } from './pdf-pictures';

type PdfMatrix = [number, number, number, number, number, number];

export interface LookSamples {
	picture?: PdfImageResource;
	reflection?: PdfImageResource;
}

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}

export const PICTURE_LOOK_NOTE =
	'Some picture colour effects, soft edges or reflections were left out because the picture could not be decoded.';

/** Identifies the samples a picture's look bakes. */
export function lookKey(picture: DocxPdfPicture): string {
	const look = picture.look;
	return JSON.stringify([
		picture.partName,
		look?.recolor,
		look?.softEdgePx,
		look?.reflection,
		picture.pictureFill?.crop,
		look?.softEdgePx ? [picture.widthPx, picture.heightPx] : undefined,
	]);
}

/** The picture's recoloured or soft-edged samples and its reflection; undefined when undecodable. */
export async function bakeLookSamples(
	picture: DocxPdfPicture,
	resource: PdfImageResource | null | undefined,
): Promise<LookSamples | undefined> {
	const look = picture.look;
	const raw = resource && look ? await rawPictureSamples(resource) : undefined;
	if (!raw || !look) return undefined;
	const crop = picture.pictureFill?.crop;
	const colored = recolorSamples(raw, look);
	const reflection = look.reflection && reflectionSamples(colored, crop, look.reflection);
	const soft = look.softEdgePx
		? softEdgeSamples(
				colored,
				crop,
				{ width: picture.widthPx, height: picture.heightPx },
				look.softEdgePx,
			)
		: undefined;
	const changed = soft ?? (look.recolor ? colored : undefined);
	return { ...(changed ? { picture: changed } : {}), ...(reflection ? { reflection } : {}) };
}

/** The matrix that rotates and flips a picture about its centre (`box` is its frame). */
export function pictureTransformMatrix(picture: DocxPdfPicture, box: Box): PdfMatrix {
	const transform = picture.transform;
	const angle = ((transform?.rotation ?? 0) * Math.PI) / 180;
	const a = Math.cos(angle) * (transform?.flipH ? -1 : 1);
	const b = Math.sin(angle) * (transform?.flipH ? -1 : 1);
	const c = -Math.sin(angle) * (transform?.flipV ? -1 : 1);
	const d = Math.cos(angle) * (transform?.flipV ? -1 : 1);
	const cx = box.x + box.width / 2;
	const cy = box.y + box.height / 2;
	const shift = picture.inlinePictureFrame?.sideways ? (box.width - box.height) / 2 : 0;
	return [a, b, c, d, cx - shift - a * cx - c * cy, cy + shift - b * cx - d * cy];
}

/** Runs `paint` in the picture's rotated and flipped space. */
function inPictureSpace(page: PdfVectorPage, picture: DocxPdfPicture, box: Box, paint: () => void) {
	if (!picture.transform) {
		paint();
		return;
	}
	page.save();
	page.concat(pictureTransformMatrix(picture, box));
	paint();
	page.restore();
}

/** Paints what lies under the picture: its glow and its reflection. */
export function paintLookUnder(
	page: PdfVectorPage,
	picture: DocxPdfPicture,
	look: PictureLook,
	box: Box,
	samples: LookSamples | undefined,
): void {
	inPictureSpace(page, picture, box, () => {
		paintPictureGlow(page, look, box);
		if (samples?.reflection) paintPictureReflection(page, look, box, samples.reflection);
	});
}

/** Paints what lies over the picture: its inner shadow and its border. */
export function paintLookOver(
	page: PdfVectorPage,
	picture: DocxPdfPicture,
	look: PictureLook,
	box: Box,
): void {
	inPictureSpace(page, picture, box, () => {
		paintPictureInnerShadow(page, look, box);
		paintPictureOutline(page, look, box);
	});
}
