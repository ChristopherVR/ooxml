/**
 * Resample the rasters a slide preview draws to a target resolution, for thumbnails: the same
 * crop-aware ppi target as Compress Pictures (`pictureResampleScale`), run in the same picture
 * worker, without changing the deck. Every preview shares one worker and one queue, so previews
 * drawn together still decode one picture at a time.
 *
 * @module render/resample-slide-pictures
 */
import type { PicturePptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { hasShapeProperties, isDirectPicture } from 'ooxml-core/pptx';

import { pictureResampleScale, type PictureCompression } from '../../form/picture-compression';
import { walkAndPatchElements } from '../loader/element-patch-walker';
import type { CanvasSize } from '../types';
import { createPictureWorker, localPictureBlob } from '../web-components/picture-worker-client';
import { isImageTiled } from './image-tiling';

type DrawnPicture = { url: string } & Pick<PictureCompression, 'width' | 'height' | 'crop'>;
type PictureWorker = ReturnType<typeof createPictureWorker>;

const UNCROPPED: PictureCompression['crop'] = [0, 0, 0, 0];

/**
 * The raster an element draws stretched over its box. A tile is drawn at the picture's own pixel
 * size, and an SVG variant is drawn instead of the raster, so neither is a candidate.
 */
function drawnPicture(element: PptxElement): DrawnPicture | undefined {
	const { width, height } = element;
	if (isDirectPicture(element)) {
		return element.imageData && !element.svgData && !isImageTiled(element)
			? {
					url: element.imageData,
					width,
					height,
					crop: [
						element.cropLeft ?? 0,
						element.cropTop ?? 0,
						element.cropRight ?? 0,
						element.cropBottom ?? 0,
					],
				}
			: undefined;
	}
	const style = hasShapeProperties(element) ? element.shapeStyle : undefined;
	return style?.fillMode === 'image' && style.fillImageUrl && style.fillImageMode !== 'tile'
		? { url: style.fillImageUrl, width, height, crop: UNCROPPED }
		: undefined;
}

/**
 * A slide background image as the picture its fill is, over the whole slide, with the
 * background's crop and tile. React draws it so; the other bindings stretch the whole image,
 * which a crop-aware target never draws below the target either.
 */
function backgroundPicture(
	slide: PptxSlide,
	canvasSize: CanvasSize,
): PicturePptxElement | undefined {
	return slide.backgroundImage
		? {
				id: 'slide-background',
				type: 'picture',
				x: 0,
				y: 0,
				...canvasSize,
				...slide.backgroundImageProperties,
				imageData: slide.backgroundImage,
			}
		: undefined;
}

function withUrl(element: PptxElement, url: string): PptxElement {
	if (isDirectPicture(element)) return { ...element, imageData: url };
	return hasShapeProperties(element) && element.shapeStyle
		? { ...element, shapeStyle: { ...element.shapeStyle, fillImageUrl: url } }
		: element;
}

/** The worker every preview resamples in, started by the first picture, closed when none waits. */
let sharedWorker: PictureWorker | undefined;
let waiting = 0;
let queue: Promise<unknown> = Promise.resolve();
const NEVER_ABORTED = new AbortController().signal;

/** Run `job` in the shared worker after every job queued before it. */
function inPictureWorker<T>(job: (worker: PictureWorker) => Promise<T>): Promise<T> {
	waiting++;
	const run = queue.then(() => {
		// A worker that timed out or crashed has closed itself; start another.
		if (sharedWorker?.closed) sharedWorker = undefined;
		return job((sharedWorker ??= createPictureWorker(NEVER_ABORTED)));
	});
	queue = run
		.catch(() => undefined)
		.finally(() => {
			if (--waiting === 0) {
				sharedWorker?.close();
				sharedWorker = undefined;
			}
		});
	return run;
}

/** The URL of `picture` resampled to `ppi`, or its own URL when it is kept. */
function resample({ url, ...frame }: DrawnPicture, ppi: number, ownedUrls: string[]) {
	return inPictureWorker(async (worker) => {
		const opened = await worker.open(await localPictureBlob(url, NEVER_ABORTED));
		const options = { ...frame, ppi, deleteCrop: false };
		if (pictureResampleScale(opened, options) >= 1) return url;
		const result = await worker.send({ kind: 'compress', options });
		if (result.kind !== 'compressed') return url;
		const resampled = URL.createObjectURL(result.image);
		ownedUrls.push(resampled);
		return resampled;
	}).catch(() => url);
}

/**
 * `slide` with each raster it draws (pictures, also in groups, picture fills and the background)
 * resampled to at most `ppi` pixels per inch of its displayed size. A picture already within the
 * target, a tile, an SVG variant, or one the worker cannot open (not a PNG or JPEG, past the raster
 * limits, undecodable) keeps its URL. The new Blob URLs are pushed to `ownedUrls` for the caller
 * to revoke.
 */
export async function resampleSlidePictures(
	slide: PptxSlide,
	canvasSize: CanvasSize,
	ppi: number,
	ownedUrls: string[],
): Promise<PptxSlide> {
	const drawn = new Map<PptxElement, DrawnPicture>();
	walkAndPatchElements(slide.elements, (element) => {
		const picture = drawnPicture(element);
		if (picture) drawn.set(element, picture);
		return element;
	});
	// Queued together, so the shared worker stays open for the whole slide.
	const queued = [...drawn].map(([element, picture]) =>
		resample(picture, ppi, ownedUrls).then((url) => [element, url] as const),
	);
	const background = backgroundPicture(slide, canvasSize);
	const backgroundFrame = background && drawnPicture(background);
	const backgroundImage = backgroundFrame && (await resample(backgroundFrame, ppi, ownedUrls));
	const urls = new Map(await Promise.all(queued));
	const elements = walkAndPatchElements(slide.elements, (element) => {
		const url = urls.get(element);
		return url && url !== drawn.get(element)?.url ? withUrl(element, url) : element;
	});
	return { ...slide, elements, ...(backgroundImage ? { backgroundImage } : {}) };
}
