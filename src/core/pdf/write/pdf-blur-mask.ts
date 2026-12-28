/**
 * A blurred silhouette for soft shadows in a vector PDF. PDF has no blur, so the shapes are
 * rasterised (anti-aliased scanlines for fills, distance to the outline for strokes) at a
 * resolution set by the blur, blurred with a Gaussian (three box passes) and written as one
 * small image of the shadow colour whose soft mask (`/SMask`) is the blurred coverage. Only the
 * shadow is a picture; the shapes and text above it stay vectors. DOM-free.
 */
import type { PathSegment } from './pdf-path';
import {
	fillCoverage,
	flattenSegments,
	gaussianBlur,
	IDENTITY,
	strokeCoverage,
	transformed,
	type Point,
} from './pdf-raster';
import type { PdfImageResource, PdfVectorPage } from './pdf-vector';

/** One shape of a silhouette, in its own units mapped by `matrix` (SVG order, a b c d e f). */
export interface SilhouettePart {
	segments: readonly PathSegment[];
	/** Fill rule when the part is filled. */
	fill?: 'nonzero' | 'evenodd';
	/** Stroke width when the part is stroked, in the part's units. */
	stroke?: number;
	/** How the stroke ends, in PDF's numbers: 0 flat (when left out), 1 round, 2 square. */
	cap?: number;
	matrix?: readonly number[];
}

export interface BlurredSilhouette {
	resource: PdfImageResource;
	/** The image's box in silhouette units (y down: `y` is its top edge). */
	x: number;
	y: number;
	width: number;
	height: number;
}

/** Longest side of the raster in pixels: a blurred edge needs few. */
const MAX_SIDE = 384;

interface SilhouetteSampling {
	minimumPixelSize?: number;
	/** Extra room before the left and top edges, in silhouette units. */
	leadingPadding?: readonly [number, number];
}

/** Coverage of a set of parts, one float per pixel (0..1), row 0 at the top. */
export interface CoverageRaster {
	data: Float32Array;
	width: number;
	height: number;
	/** Left and top edge and the size of a pixel, in silhouette units. */
	left: number;
	top: number;
	pixel: number;
}

const partScale = (part: SilhouettePart): number => {
	const m = part.matrix ?? IDENTITY;
	return Math.sqrt(Math.abs(m[0]! * m[3]! - m[1]! * m[2]!));
};

/**
 * An empty raster over the parts with `pad` units around them, its pixels at least `detail`
 * units; `undefined` when the parts have no extent.
 */
export function emptyRaster(
	parts: readonly SilhouettePart[],
	pad: number,
	detail: number,
	[leadX, leadY]: readonly [number, number] = [0, 0],
): CoverageRaster | undefined {
	let minX = Infinity,
		minY = Infinity,
		maxX = -Infinity,
		maxY = -Infinity,
		reach = 0;
	for (const part of parts) {
		// The corner of a square end lies further out.
		if (part.stroke)
			reach = Math.max(reach, part.stroke * partScale(part) * (part.cap! > 1 ? 0.71 : 0.5));
		for (const segment of part.segments) {
			if (segment.t === 'Z') continue;
			const coordinates =
				segment.t === 'C'
					? [segment.x1, segment.y1, segment.x2, segment.y2, segment.x, segment.y]
					: [segment.x, segment.y];
			for (let i = 0; i < coordinates.length; i += 2) {
				const [x, y] = transformed(part.matrix ?? IDENTITY, coordinates[i]!, coordinates[i + 1]!);
				minX = Math.min(minX, x);
				minY = Math.min(minY, y);
				maxX = Math.max(maxX, x);
				maxY = Math.max(maxY, y);
			}
		}
	}
	const room = pad + reach;
	if (!Number.isFinite(minX + minY + maxX + maxY + room) || room < 0) return undefined;
	const spanX = maxX - minX + 2 * room + leadX;
	const spanY = maxY - minY + 2 * room + leadY;
	const pixel = Math.max(detail, Math.max(spanX, spanY) / MAX_SIDE, 1e-6);
	const width = Math.max(1, Math.ceil(spanX / pixel));
	const height = Math.max(1, Math.ceil(spanY / pixel));
	return {
		data: new Float32Array(width * height),
		width,
		height,
		left: minX - room - leadX,
		top: minY - room - leadY,
		pixel,
	};
}

/** Draws the parts' coverage into `raster`. Returns false when they cover nothing. */
export function coverParts(raster: CoverageRaster, parts: readonly SilhouettePart[]): boolean {
	const { data: fills, width, height, left, top, pixel } = raster;
	const toPixels = [1 / pixel, 0, 0, 1 / pixel, -left / pixel, -top / pixel];
	const strokes = new Float32Array(width * height);
	const nonzero: Point[][] = [];
	for (const part of parts) {
		const m = part.matrix ?? IDENTITY;
		const matrix = [
			m[0]! * toPixels[0]!,
			m[1]! * toPixels[3]!,
			m[2]! * toPixels[0]!,
			m[3]! * toPixels[3]!,
			m[4]! * toPixels[0]! + toPixels[4]!,
			m[5]! * toPixels[3]! + toPixels[5]!,
		];
		const lines = flattenSegments(part.segments, matrix, 0.5);
		if (part.fill === 'evenodd')
			fillCoverage(
				fills,
				width,
				height,
				lines.map((line) => line.points),
				true,
			);
		else if (part.fill) nonzero.push(...lines.map((line) => line.points));
		if (part.stroke)
			for (const line of lines) {
				const half = (part.stroke * partScale(part)) / 2 / pixel;
				strokeCoverage(strokes, width, height, line, half, part.cap);
			}
	}
	if (nonzero.length) fillCoverage(fills, width, height, nonzero, false);
	let any = false;
	for (let index = 0; index < fills.length; index++) {
		const fill = Math.min(1, fills[index]!);
		fills[index] = 1 - (1 - fill) * (1 - strokes[index]!);
		if (fills[index]! > 0) any = true;
	}
	return any;
}

/** A raster's values (0..1) as 8-bit samples. */
export function rasterBytes(data: Float32Array): Uint8Array {
	const bytes = new Uint8Array(data.length);
	for (let index = 0; index < data.length; index++)
		bytes[index] = Math.round(Math.max(0, Math.min(1, data[index]!)) * 255);
	return bytes;
}

/** A picture of one colour (0..1 channels) whose opacity is the raster. */
export function rasterPicture(
	raster: CoverageRaster,
	color: { r: number; g: number; b: number },
): BlurredSilhouette {
	const { width, height, pixel } = raster;
	const rgb = new Uint8Array(width * height * 3);
	const channels = [color.r, color.g, color.b].map((c) =>
		Math.round(Math.max(0, Math.min(1, c)) * 255),
	);
	for (let index = 0; index < rgb.length; index++) rgb[index] = channels[index % 3]!;
	return {
		resource: { width, height, data: rgb, alpha: { data: rasterBytes(raster.data) } },
		x: raster.left,
		y: raster.top,
		width: width * pixel,
		height: height * pixel,
	};
}

/**
 * The parts' silhouette blurred with a Gaussian of deviation `sigma` (silhouette units), as an
 * image of `color` (0..1 channels) with the blurred coverage as its alpha; `undefined` when the
 * parts cover nothing.
 */
export function blurredSilhouette(
	parts: readonly SilhouettePart[],
	sigma: number,
	color: { r: number; g: number; b: number },
	{ minimumPixelSize = 0, leadingPadding = [0, 0] }: SilhouetteSampling = {},
): BlurredSilhouette | undefined {
	if (!(sigma >= 0)) return undefined;
	const raster = emptyRaster(
		parts,
		3 * sigma,
		Math.max(sigma / 3, minimumPixelSize),
		leadingPadding,
	);
	if (!raster || !coverParts(raster, parts)) return undefined;
	gaussianBlur(raster.data, raster.width, raster.height, sigma / raster.pixel);
	return rasterPicture(raster, color);
}

/** Paints a picture made in silhouette units (y down) at `opacity`. */
export function drawSilhouettePicture(
	page: PdfVectorPage,
	picture: BlurredSilhouette,
	opacity: number,
): void {
	page.save();
	if (opacity < 1) page.alpha(Math.min(1, opacity));
	page.concat([picture.width, 0, 0, -picture.height, picture.x, picture.y + picture.height]);
	page.drawImage(picture.resource);
	page.restore();
}

/** The pictures of a page by what they show: shapes that repeat on it share one. */
const painted = new WeakMap<PdfVectorPage, Map<string, BlurredSilhouette>>();
/** Outlines of more segments than this are painted each time, not compared. */
const MAX_COMPARED = 64;

/**
 * Paints the blurred silhouette of `parts` at `opacity` in the current space (y down). Returns
 * false when there was nothing to paint.
 */
export function drawBlurredSilhouette(
	page: PdfVectorPage,
	parts: readonly SilhouettePart[],
	sigma: number,
	color: { r: number; g: number; b: number },
	opacity: number,
	sampling?: SilhouetteSampling,
): boolean {
	if (!(opacity > 0)) return false;
	const small = parts.reduce((sum, part) => sum + part.segments.length, 0) <= MAX_COMPARED;
	const key = small && JSON.stringify([parts, sigma, color, sampling]);
	const known = painted.get(page) ?? new Map<string, BlurredSilhouette>();
	painted.set(page, known);
	const mask = (key && known.get(key)) || blurredSilhouette(parts, sigma, color, sampling);
	if (!mask) return false;
	if (key) known.set(key, mask);
	drawSilhouettePicture(page, mask, opacity);
	return true;
}
