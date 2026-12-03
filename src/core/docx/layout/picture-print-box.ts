import { EMU_PER_INCH, EMU_PER_PIXEL, PIXELS_PER_INCH, TWIPS_PER_INCH } from '../../units';
import type { LayoutObject } from './input';

/** A direct DrawingML picture with neither source cropping nor a transformed coordinate system. */
export function isDirectPictureBox(
	picture: Pick<LayoutObject, 'pictureFill' | 'transform'>,
): boolean {
	const { pictureFill, transform } = picture;
	const crop = pictureFill?.crop;
	return Boolean(
		pictureFill &&
		!crop?.cropLeft &&
		!crop?.cropRight &&
		!crop?.cropTop &&
		!crop?.cropBottom &&
		!transform?.rotation &&
		!transform?.flipH &&
		!transform?.flipV,
	);
}

/** Word truncates DrawingML extents to whole twips when it lays out a picture frame. */
export function pictureFrameExtentPx(extent: number): number {
	const emu = Math.round(extent * EMU_PER_PIXEL);
	return (Math.floor((emu * TWIPS_PER_INCH) / EMU_PER_INCH) * PIXELS_PER_INCH) / TWIPS_PER_INCH;
}
