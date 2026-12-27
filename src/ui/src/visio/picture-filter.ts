// The Blur, Sharpen and Denoise cells of a picture. The page is drawn with the plain picture; what
// works the pixels out (`picture-painter.ts` and its worker) loads with the first such picture and
// swaps the picture when it is ready. Reading and saving a drawing never touch the pixels.
import { VISIO_PICTURE_FILTER_NOTE, visioPictureFilterText } from 'ooxml-core/visio/ui';
import type { RenderResources } from './render-resources';

type Painter = typeof import('./picture-painter');
let painter: Painter | undefined;

/** The painter once it has loaded, for a picture that is worked out already. */
export const picturePainter = (): Painter | undefined => painter;
export const loadPicturePainter = async (): Promise<Painter> =>
	(painter ??= await import('./picture-painter'));

/** Whether an exported page has pictures shown without their blur, sharpening or noise reduction. */
export const hasPlainPictures = (svg: string): boolean => svg.includes(' data-picture-filter=');

/**
 * Has the pictures that were drawn plain painted, or marks them in static output, for
 * `bakePictureFilters`: blur, sharpen, denoise and the size in pixels. A picture that stays plain is
 * in `warnings`, or told to `note` once when that turns out later.
 */
export function paintFilters(
	resources: RenderResources,
	warnings: Set<string>,
	note?: (message: string) => void,
): Promise<void> | undefined {
	const { unpainted, hold, portable } = resources;
	if (portable)
		for (const [image, node] of unpainted) {
			node.setAttribute('data-picture-filter', visioPictureFilterText(image));
			warnings.add(VISIO_PICTURE_FILTER_NOTE);
		}
	if (!hold || !unpainted.length) return undefined;
	const missed = () =>
		// After the page is shown, since this can come at once.
		queueMicrotask(() => {
			if (resources.disposed) return;
			note?.(VISIO_PICTURE_FILTER_NOTE);
			note = undefined;
		});
	// Taken before the last drawing of this page lets go of its pictures, their work goes on.
	return (
		painter
			? painter.paintLater(resources, missed)
			: loadPicturePainter().then((loaded) => loaded.paintLater(resources, missed))
	).catch(missed);
}
