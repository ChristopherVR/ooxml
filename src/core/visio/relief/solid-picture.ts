import { decodeLoadedJpeg, loadJpegDecoder, jpegScansTooOften } from '../../drawingml/jpeg-raster';
import { decodeInspectedPng, type DecodedRaster } from '../../drawingml/raster-decode';
import { rasterImageInfo, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { hasBevelSize, WIRE_FRAME } from '../bevel-3d';
import type { VisioShape } from '../model';
import { polygonData, type Projection } from '../solid-3d';
import { hasVisioPictureFilter } from '../ui/picture-filter';
import { visioPictureTone } from '../ui/picture-tone';
import { closedOutline, visioFillOutline } from '../fill-outline';
import { clamp } from './relief-paint';
import { reliefEdges } from './relief-outline';
import { flat, outlinesOf, type Body } from './solid-body';
import type { SolidBudget } from './solid-parts';

let jpeg: Awaited<ReturnType<typeof loadJpegDecoder>> | undefined;
let gif: typeof import('../../drawingml/gif-decode') | undefined;

/** PNG is also used for hatches. The other decoders are only needed on pictures with a bevel. */
export function solidPictureDecoder({ image, style }: VisioShape): 'jpeg' | 'gif' | undefined {
	if (
		!image ||
		!hasBevelSize(style.bevel) ||
		style.bevel.material === WIRE_FRAME ||
		hasVisioPictureFilter(image)
	)
		return undefined;
	if (image.mimeType === 'image/jpeg' && !jpeg) return 'jpeg';
	if (image.mimeType === 'image/gif' && !gif) return 'gif';
	return undefined;
}

export async function loadSolidPictureDecoder(kind: 'jpeg' | 'gif'): Promise<void> {
	if (kind === 'jpeg') jpeg ??= await loadJpegDecoder();
	else gif ??= await import('../../drawingml/gif-decode');
}

export interface PictureBudget {
	bytes: number;
	pixels: number;
	read: Map<Uint8Array, DecodedRaster | undefined>;
}

/** Count a source once per page, including failed reads. Keep at most 16 MB of its decoded pixels. */
function decode(bytes: Uint8Array, budget: PictureBudget): DecodedRaster | undefined {
	if (budget.read.has(bytes)) return budget.read.get(bytes);
	if (bytes.length > budget.bytes || budget.pixels <= 0) return undefined;
	budget.read.set(bytes, undefined);
	budget.bytes -= Math.max(bytes.length, 16_384);
	const info = rasterImageInfo(bytes);
	if (!info) return undefined;
	const size = info.pixelWidth * info.pixelHeight;
	if (size > budget.pixels) return undefined;
	budget.pixels -= Math.max(size, 32_768);
	let raster: DecodedRaster | undefined;
	try {
		if (info.mimeType === 'image/png') raster = decodeInspectedPng(bytes, info);
		// At most 32 passes over the page's pixels, even for many small progressive pictures.
		else if (
			info.mimeType === 'image/jpeg' &&
			jpeg &&
			!jpegScansTooOften(bytes, RASTER_IMAGE_LIMITS.maxPixels)
		)
			raster = decodeLoadedJpeg(jpeg, bytes, info);
		else if (info.mimeType === 'image/gif' && gif && !gif.isAnimatedGif(bytes)) {
			const frame = gif.decodeGifFirstFrame(bytes);
			if (!frame) return undefined;
			const rgb = new Uint8Array(size * 3);
			const alpha = new Uint8Array(size);
			for (let i = 0; i < size; i++) {
				for (let c = 0; c < 3; c++) rgb[3 * i + c] = frame.rgba[4 * i + c]!;
				alpha[i] = frame.rgba[4 * i + 3]!;
			}
			raster = {
				width: frame.width,
				height: frame.height,
				rgb,
				...(alpha.includes(0) && { alpha }),
			};
		}
	} catch {
		// The original picture can still be drawn flat when a decoder refuses its encoding.
		return undefined;
	}
	budget.read.set(bytes, raster);
	return raster;
}

// Two pictures can have the same outline, placement and light. Do not keep their bytes with the bevel.
const ids = new WeakMap<Uint8Array, number>();
let last = 0;

/** The colours of a picture in the shape's coordinates, before the lamps light each surface. */
export function pictureBody(shape: VisioShape, budget: SolidBudget): Body | undefined {
	const { image } = shape;
	if (!image) return undefined;
	const { bytes, x = 0, y = 0, width = shape.width, height = shape.height, opacity = 1 } = image;
	if (!(width > 0 && height > 0)) return undefined;
	const outline = shape.pictureClip ?? `M 0 0 H ${shape.width} V ${shape.height} H 0 Z`;
	const paths = outlinesOf(flat(closedOutline(visioFillOutline(outline))));
	const edges = reliefEdges(paths, budget.walls);
	if (!edges.length) return undefined;
	const body: Body = {
		area: { edges, fills: [edges], reach: Infinity },
		fill: '#808080',
		opacity,
		plain: true,
		picture: 'opaque',
	};
	// The walls of a picture with depth and the wire frame need only its outline.
	if (!hasBevelSize(shape.style.bevel) || shape.style.bevel.material === WIRE_FRAME) return body;
	if (budget.solids <= 0 || hasVisioPictureFilter(image)) return body;
	const raster = decode(bytes, budget.pictures);
	if (!raster) return body;
	if (!ids.has(bytes)) ids.set(bytes, ++last);
	const tone = visioPictureTone(image);
	const levels = Float64Array.from({ length: 256 }, (_, v) => {
		if (!tone) return v / 255;
		const step = Math.round(255 * clamp(tone.slope * (v / 255) + tone.intercept));
		return Math.round(255 * (step / 255) ** tone.exponent) / 255;
	});
	const { width: columns, height: rows, rgb, alpha } = raster;
	const pixel = [0, 0, 0, 0];
	const fillAt = (px: number, py: number) => {
		const col = Math.floor(((px - x) / width) * columns);
		const row = Math.floor((1 - (py - y) / height) * rows);
		const at = row * columns + col;
		const inside = col >= 0 && col < columns && row >= 0 && row < rows;
		for (let c = 0; c < 3; c++) pixel[c] = inside ? levels[rgb[3 * at + c]!]! : 0;
		pixel[3] = inside ? (alpha ? alpha[at]! / 255 : 1) : 0;
		return pixel;
	};
	const paintKey = JSON.stringify([ids.get(bytes), x, y, width, height, tone]);
	return { ...body, fillAt, paintKey, picture: alpha ? 'alpha' : 'opaque' };
}

/** When every pixel covers its frame, the shadow can follow all four corners in perspective. */
export function pictureShadow(
	shape: VisioShape,
	projection: Projection,
	body: Body,
): string | undefined {
	if (!shape.image || shape.pictureClip || !body.fillAt || body.picture !== 'opaque')
		return undefined;
	const { width: w, height: h } = shape;
	const { x = 0, y = 0, width = w, height = h } = shape.image;
	if (x > 0 || y > 0 || x + width < w || y + height < h) return undefined;
	return polygonData(
		[
			projection.point(0, 0),
			projection.point(w, 0),
			projection.point(w, h),
			projection.point(0, h),
		],
		true,
	);
}
