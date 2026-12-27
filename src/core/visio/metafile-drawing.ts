import type { VisioImage, VisioShape } from './model';
import type { Report } from './sheet';

/**
 * What a page may ask of the browser for its metafiles: the bytes of their SVG times the places it
 * is drawn at. They have no pixels of their own, so the limits on decoded pixels say nothing about
 * them. A megabyte takes 10 to 50 ms to paint.
 */
export const VISIO_METAFILE_PAGE_BYTES = 64 * 1024 * 1024;

/** True for the SVG picture of a metafile, which is drawn anew at every place and every size. */
export const isDrawnMetafile = (image: VisioImage): boolean =>
	image.sourceMimeType === 'image/x-emf' && image.mimeType === 'image/svg+xml';

/** Leaves out the metafiles of a page past the limit, in the order they are drawn. */
export function limitMetafileDrawing(shapes: readonly VisioShape[], report: Report): void {
	let bytes = 0;
	const visit = (shape: VisioShape): void => {
		const { image } = shape;
		if (image && isDrawnMetafile(image)) {
			if (bytes + image.bytes.length > VISIO_METAFILE_PAGE_BYTES) {
				delete shape.image;
				report(
					'emf-page-limit',
					'This metafile is not shown: the page has more metafile artwork than can be drawn in reasonable time.',
					{ shapeId: shape.id },
				);
			} else bytes += image.bytes.length;
		}
		shape.children.forEach(visit);
	};
	shapes.forEach(visit);
}
