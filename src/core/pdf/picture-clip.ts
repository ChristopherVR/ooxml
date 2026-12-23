/**
 * What a clipping path leaves of a picture. A clip that is a rectangle in the picture's own rows
 * and columns only says which part shows (`crop`), so a JPEG stays as it is. Any other clip becomes
 * the picture's alpha: its pixels are decoded, small ones repeated so the edge of the clip is drawn
 * at about two pixels a point. Loaded by the first page on which a clip cuts a picture.
 */
import { decodePng } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';
import { regionArea, type Region } from '../geometry/polygon-region';
import { pointBounds, type ClipBox } from './content-clip';
import { unitBox } from './content-images';
import { clipRegion, isWhole } from './content-cut';
import type { PdfDocument } from './document';
import { PIXEL_WORK } from './images';
import { apply, invert, multiply, type Matrix } from './matrix';
import type { PdfPageImage } from './page-content';
import { regionMask, withinPixels } from './region-mask';

/** Pixels a point the edge of a clip is drawn with, where the picture has fewer. */
const EDGE_PIXELS = 2;
/** The pixels a picture is enlarged to at most for its clip. */
const MAX_MASK_PIXELS = 4_000_000;

interface Pixels {
	width: number;
	height: number;
	rgb: Uint8Array;
	alpha?: Uint8Array;
}

async function pixelsOf(image: PdfPageImage, data: Uint8Array): Promise<Pixels | undefined> {
	if (image.format === 'png') return decodePng(data);
	const { decodable, jpegPixels } = await import('./jpeg-pixels');
	const { pixelWidth: width, pixelHeight: height } = image;
	if (!decodable(width, height)) return undefined;
	const rgb = await jpegPixels(data, width, height);
	return rgb && { width, height, rgb };
}

/** How often each pixel is repeated along a side of `points` length. */
function repeats(points: [number, number], width: number, height: number): [number, number] {
	let across = Math.max(1, Math.ceil((points[0] * EDGE_PIXELS) / width));
	let down = Math.max(1, Math.ceil((points[1] * EDGE_PIXELS) / height));
	const over = Math.sqrt((width * across * height * down) / MAX_MASK_PIXELS);
	if (over > 1) {
		across = Math.max(1, Math.floor(across / over));
		down = Math.max(1, Math.floor(down / over));
	}
	return [across, down];
}

/**
 * The picture as `clip` leaves it: `none` when the clip hides all of it, and undefined when the clip
 * could not be applied. `matrix` leads from the picture's unit square to the page.
 */
export async function clipPicture(
	document: PdfDocument,
	image: PdfPageImage,
	matrix: Matrix,
	clip: ClipBox,
	page: { left: number },
): Promise<PdfPageImage | 'none' | undefined> {
	const { data, pixelWidth, pixelHeight } = image;
	const back = invert(matrix);
	if (!data || !back || pixelWidth < 1 || pixelHeight < 1) return undefined;
	const [across, down] = repeats(
		[Math.hypot(matrix[0], matrix[1]), Math.hypot(matrix[2], matrix[3])],
		pixelWidth,
		pixelHeight,
	);
	const [width, height] = [pixelWidth * across, pixelHeight * down];
	const region = clipRegion(clip, document.work.clip);
	// The picture's first row is at the top of its unit square, whose y axis points up.
	const toPixels = multiply(back, [width, 0, 0, -height, 0, height]);
	const shown =
		region &&
		withinPixels(
			{ polygons: region.polygons.map((points) => points.map(([x, y]) => apply(toPixels, x, y))) },
			width,
			height,
			document.work.clip,
		);
	if (!shown) return undefined;
	const area = regionArea(shown);
	if (!shown.polygons.length || area === 0) return 'none';
	// The pixels a square point of the page holds.
	const scale = (width * height) / Math.abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]);
	if (isWhole(area, width * height, scale)) return image;
	const part = pointBounds(shown.polygons.flat());
	const placed = (x0: number, y0: number, x1: number, y1: number) =>
		unitBox([(x1 - x0) / width, 0, 0, (y1 - y0) / height, x0 / width, 1 - y1 / height], matrix);
	if (isWhole(area, (part.x1 - part.x0) * (part.y1 - part.y0), scale))
		return {
			...image,
			...placed(part.x0, part.y0, part.x1, part.y1),
			crop: {
				left: part.x0 / width,
				top: part.y0 / height,
				right: 1 - part.x1 / width,
				bottom: 1 - part.y1 / height,
			},
		};
	// Whole pixels of the picture, so that repeating them starts at an edge.
	const left = Math.floor(part.x0 / across);
	const top = Math.floor(part.y0 / down);
	const columns = Math.ceil(part.x1 / across) - left;
	const rows = Math.ceil(part.y1 / down) - top;
	const [outWidth, outHeight] = [columns * across, rows * down];
	const cost = (pixelWidth * pixelHeight + outWidth * outHeight) * PIXEL_WORK;
	if (document.work.imageLeft < cost || page.left < cost) return undefined;
	document.work.imageLeft -= cost;
	page.left -= cost;
	const pixels = await pixelsOf(image, data);
	if (!pixels || pixels.width !== pixelWidth || pixels.height !== pixelHeight) return undefined;
	const moved: Region = {
		polygons: shown.polygons.map((points) =>
			points.map(([x, y]) => [x - left * across, y - top * down]),
		),
	};
	const alpha = regionMask(moved, outWidth, outHeight);
	const rgb = new Uint8Array(outWidth * outHeight * 3);
	for (let y = 0; y < outHeight; y++)
		for (let x = 0; x < outWidth; x++) {
			const from = (top + Math.floor(y / down)) * pixelWidth + left + Math.floor(x / across);
			const to = y * outWidth + x;
			for (let c = 0; c < 3; c++) rgb[to * 3 + c] = pixels.rgb[from * 3 + c]!;
			if (pixels.alpha) alpha[to] = Math.round((alpha[to]! * pixels.alpha[from]!) / 255);
		}
	const png = encodePng(outWidth, outHeight, rgb, alpha);
	document.work.keptBytesLeft -= png.length;
	if (document.work.keptBytesLeft < 0) return undefined;
	return {
		...image,
		...placed(left * across, top * down, left * across + outWidth, top * down + outHeight),
		pixelWidth: outWidth,
		pixelHeight: outHeight,
		format: 'png',
		data: png,
	};
}
