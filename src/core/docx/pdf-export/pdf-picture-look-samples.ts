// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The parts of a picture's look PDF export bakes into samples (recolouring, soft edges and the
// reflection) and paints around the picture (glow and reflection under it, border over it), in the
// picture's rotated and flipped space.
import { rawPictureSamples } from '../../pdf/picture-samples';
import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { PictureLook } from '../picture-look';
import {
	clipToPictureShape,
	paintPictureGlow,
	paintPictureInnerShadow,
	paintPictureOutline,
	paintPictureReflection,
	recolorSamples,
	reflectionSamples,
	softEdgeSamples,
} from './pdf-picture-look';
import type { DocxPdfPicture } from './pdf-pictures';
import { bevelSamples, cameraBounds, cameraSamples } from './pdf-picture-3d';

type PdfMatrix = [number, number, number, number, number, number];

export interface LookSamples {
	picture?: PdfImageResource;
	reflection?: PdfImageResource;
	/** The picture warped through its camera, filling `cameraBounds` of its box. */
	turned?: PdfImageResource;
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
		look?.softEdgePx || look?.bevel || look?.camera
			? [picture.widthPx, picture.heightPx]
			: undefined,
		look?.bevel,
		look?.camera,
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
	const drawn = { width: picture.widthPx, height: picture.heightPx };
	let changed = soft ?? (look.recolor ? colored : undefined);
	if (look.bevel) changed = bevelSamples(changed ?? colored, crop, drawn, look.bevel);
	const turned = look.camera && cameraSamples(changed ?? colored, crop, drawn, look.camera);
	return {
		...(changed ? { picture: changed } : {}),
		...(reflection ? { reflection } : {}),
		...(turned ? { turned } : {}),
	};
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

/** Draws the picture turned by its camera: its warped samples over the turned frame's bounds. */
export function paintTurnedPicture(
	page: PdfVectorPage,
	picture: DocxPdfPicture,
	look: PictureLook,
	box: Box,
	turned: PdfImageResource,
): void {
	if (!look.camera) return;
	const bounds = cameraBounds(look.camera);
	inPictureSpace(page, picture, box, () => {
		page.save();
		clipToPictureShape(page, look, box);
		page.concat([
			bounds.width * box.width,
			0,
			0,
			-bounds.height * box.height,
			box.x + bounds.x * box.width,
			box.y + (bounds.y + bounds.height) * box.height,
		]);
		page.drawImage(turned);
		page.restore();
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
