/** Fractional crop edges `[left, top, right, bottom]` of a picture. */
export type RasterCrop = readonly [left: number, top: number, right: number, bottom: number];

/**
 * Whether the cropped areas can be cut out of the stored pixels: the crop takes something away, adds
 * nothing around the picture (a negative edge) and leaves a part, however small.
 */
export function canDeleteCrop(crop: RasterCrop | undefined): crop is RasterCrop {
	return (
		crop !== undefined &&
		crop.every((edge) => edge >= 0) &&
		crop.some((edge) => edge > 0) &&
		crop[0] + crop[2] < 1 &&
		crop[1] + crop[3] < 1
	);
}
