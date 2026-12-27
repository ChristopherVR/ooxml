import type { VisioImage } from '../model';

/** Said of a drawing or a file with a picture that is shown without its cells. */
export const VISIO_PICTURE_FILTER_NOTE =
	'The blur, sharpening or noise reduction of a picture is not shown.';

/** Whether the Blur, Sharpen or Denoise cell of a picture changes its pixels. */
export const hasVisioPictureFilter = ({ blur, sharpen, denoise }: VisioImage): boolean =>
	!!(blur || sharpen || denoise);

/** What the Blur, Sharpen and Denoise cells of a picture need, loaded with the first such picture. */
export const loadVisioPictureFilters = () => import('../picture-filters');

/**
 * The cells and the size in pixels as one attribute of an exported picture that is shown without
 * them, for output that works them out later.
 */
export const visioPictureFilterText = (image: VisioImage): string =>
	[image.blur, image.sharpen, image.denoise, image.pixelWidth, image.pixelHeight]
		.map((value) => value ?? 0)
		.join(' ');

/** The reverse of {@link visioPictureFilterText}. */
export function readVisioPictureFilter(
	text: string,
): Required<Pick<VisioImage, 'blur' | 'sharpen' | 'denoise' | 'pixelWidth' | 'pixelHeight'>> {
	const [blur = 0, sharpen = 0, denoise = 0, pixelWidth = 0, pixelHeight = 0] = text
		.split(' ')
		.map(Number);
	return { blur, sharpen, denoise, pixelWidth, pixelHeight };
}
