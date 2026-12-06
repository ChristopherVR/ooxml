/**
 * A picture's look in the Word PDF export: the colour effects baked into its pixels, its soft
 * edge as an alpha ramp, its reflection as a flipped and faded copy, its glow as a blurred
 * silhouette and its border stroked outside its edges, as Word's own export draws them (Word
 * rasterises the effects and strokes the border half a line width outside the picture). DOM-free.
 */
import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import type { DrawingPictureCrop } from '../../drawingml/picture-crop';
import { applyBakedEffects } from '../../drawingml/picture-bake';
import { drawBlurredSilhouette } from '../../pdf/write/pdf-blur-mask';
import { parsePath, pathOperators, type PathSegment } from '../../pdf/write/pdf-path';
import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { PictureLook } from '../picture-look';
import { cssRgba } from './pdf-text';
import { cameraSegments } from './pdf-picture-3d';

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** Unfiltered 8-bit samples (RGB or grey) with an unfiltered alpha plane, or undefined. */
export async function rawPictureSamples(
	resource: PdfImageResource,
): Promise<PdfImageResource | undefined> {
	let raw = resource;
	if (resource.filter === 'DCTDecode') {
		if (resource.colorSpace === 'DeviceCMYK') return undefined;
		try {
			const { decodeInspectedJpeg } = await import('../../drawingml/jpeg-raster');
			const { rgb, width, height } = await decodeInspectedJpeg(resource.data, {
				pixelWidth: resource.width,
				pixelHeight: resource.height,
			});
			raw = { width, height, data: rgb };
		} catch {
			return undefined;
		}
	}
	const pixels = raw.width * raw.height;
	const channels = raw.data.length / pixels;
	if (
		raw.filter ||
		raw.palette ||
		(raw.bitsPerComponent ?? 8) !== 8 ||
		raw.alpha?.filter ||
		(channels !== 3 && channels !== 1) ||
		(raw.alpha && raw.alpha.data.length !== pixels)
	)
		return undefined;
	if (channels === 3) return raw;
	const rgb = new Uint8Array(pixels * 3);
	for (let index = 0; index < pixels; index++)
		rgb[index * 3] = rgb[index * 3 + 1] = rgb[index * 3 + 2] = raw.data[index]!;
	return {
		width: raw.width,
		height: raw.height,
		data: rgb,
		...(raw.alpha && { alpha: raw.alpha }),
	};
}

/** The picture's colour effects baked into its samples (RGB, or grey for grey scale results). */
export function recolorSamples(raw: PdfImageResource, look: PictureLook): PdfImageResource {
	if (!look.recolor) return raw;
	const { colorSpace, ...baked } = applyBakedEffects(
		{
			width: raw.width,
			height: raw.height,
			data: raw.data,
			...(raw.alpha ? { alpha: { data: raw.alpha.data } } : {}),
		},
		look.recolor,
	);
	return { ...baked, ...(colorSpace === 'DeviceGray' ? { colorSpace } : {}) };
}

/** The standard normal cumulative distribution (Abramowitz and Stegun 7.1.26). */
function normalCdf(value: number): number {
	const x = Math.abs(value) / Math.SQRT2;
	const t = 1 / (1 + 0.3275911 * x);
	const erf =
		1 -
		((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) *
			t *
			Math.exp(-x * x);
	return value < 0 ? (1 - erf) / 2 : (1 + erf) / 2;
}

/**
 * The opacity a soft edge leaves at `position` along a side `length` long: the shape eroded by half
 * the radius and blurred by half the radius, as the shared SVG filter (`shape-effect-filter.ts`)
 * draws it in Print Layout.
 */
export function softEdgeRamp(position: number, length: number, radius: number): number {
	const sigma = radius / 2;
	return Math.max(
		0,
		normalCdf((position - radius / 2) / sigma) -
			normalCdf((position - (length - radius / 2)) / sigma),
	);
}

/** The visible bitmap rectangle of a crop, in samples. */
function visibleSamples(raw: PdfImageResource, crop: DrawingPictureCrop | undefined) {
	const left = (crop?.cropLeft ?? 0) * raw.width;
	const top = (crop?.cropTop ?? 0) * raw.height;
	const width = Math.max(1e-6, (1 - (crop?.cropLeft ?? 0) - (crop?.cropRight ?? 0)) * raw.width);
	const height = Math.max(1e-6, (1 - (crop?.cropTop ?? 0) - (crop?.cropBottom ?? 0)) * raw.height);
	return { left, top, width, height };
}

/** Multiplies the samples' alpha by the soft edge of the drawn picture (`box` sized). */
export function softEdgeSamples(
	raw: PdfImageResource,
	crop: DrawingPictureCrop | undefined,
	drawn: { width: number; height: number },
	radius: number,
): PdfImageResource {
	const view = visibleSamples(raw, crop);
	const alpha = new Uint8Array(raw.width * raw.height);
	const columns = new Float64Array(raw.width);
	for (let x = 0; x < raw.width; x++)
		columns[x] = softEdgeRamp(
			((x + 0.5 - view.left) * drawn.width) / view.width,
			drawn.width,
			radius,
		);
	for (let y = 0; y < raw.height; y++) {
		const row = softEdgeRamp(
			((y + 0.5 - view.top) * drawn.height) / view.height,
			drawn.height,
			radius,
		);
		for (let x = 0; x < raw.width; x++) {
			const index = y * raw.width + x;
			const base = raw.alpha ? raw.alpha.data[index]! : 255;
			alpha[index] = Math.round(base * row * columns[x]!);
		}
	}
	return { ...raw, alpha: { data: alpha } };
}

/**
 * The reflection's bitmap: the visible part of the picture turned upside down, its opacity fading
 * from `startAlpha` to `endAlpha` between the start and end positions (fractions of its height).
 */
export function reflectionSamples(
	raw: PdfImageResource,
	crop: DrawingPictureCrop | undefined,
	reflection: NonNullable<PictureLook['reflection']>,
): PdfImageResource | undefined {
	const view = visibleSamples(raw, crop);
	const left = Math.max(0, Math.floor(view.left));
	const top = Math.max(0, Math.floor(view.top));
	const width = Math.min(raw.width - left, Math.round(view.width));
	const height = Math.min(raw.height - top, Math.round(view.height));
	if (width <= 0 || height <= 0) return undefined;
	const channels = raw.data.length / (raw.width * raw.height);
	const data = new Uint8Array(width * height * channels);
	const alpha = new Uint8Array(width * height);
	const { startAlpha, endAlpha, startPosition, endPosition } = reflection;
	for (let row = 0; row < height; row++) {
		// Row 0 of the reflection touches the picture's bottom edge.
		const source = top + height - 1 - row;
		const t = (row + 0.5) / height;
		const fade =
			t <= startPosition
				? startAlpha
				: t >= endPosition
					? 0
					: startAlpha +
						((endAlpha - startAlpha) * (t - startPosition)) / (endPosition - startPosition || 1);
		const from = (source * raw.width + left) * channels;
		data.set(raw.data.subarray(from, from + width * channels), row * width * channels);
		for (let x = 0; x < width; x++) {
			const base = raw.alpha ? raw.alpha.data[source * raw.width + left + x]! : 255;
			alpha[row * width + x] = Math.round(base * Math.max(0, Math.min(1, fade)));
		}
	}
	return {
		width,
		height,
		data,
		...(channels === 1 ? { colorSpace: 'DeviceGray' as const } : {}),
		alpha: { data: alpha },
	};
}

/** The picture's outline shape (its preset geometry, or its box) as path segments on the page. */
export function pictureShapePath(
	geometry: PictureLook['geometry'],
	box: Box,
): PathSegment[] | undefined {
	if (!geometry) return undefined;
	const shape = evaluatePresetShape(geometry.preset, box.width, box.height, geometry.adjustments);
	const segments = shape?.paths.flatMap((path) => parsePath(path.d) ?? []);
	if (!segments?.length) return undefined;
	const move = (x: number, y: number) => ({ x: x + box.x, y: y + box.y });
	return segments.map((segment): PathSegment => {
		if (segment.t === 'Z') return segment;
		if (segment.t === 'C') {
			const a = move(segment.x1, segment.y1);
			const b = move(segment.x2, segment.y2);
			return { t: 'C', x1: a.x, y1: a.y, x2: b.x, y2: b.y, ...move(segment.x, segment.y) };
		}
		return { t: segment.t, ...move(segment.x, segment.y) };
	});
}

function boxPath({ x, y, width, height }: Box): PathSegment[] {
	return [
		{ t: 'M', x, y },
		{ t: 'L', x: x + width, y },
		{ t: 'L', x: x + width, y: y + height },
		{ t: 'L', x, y: y + height },
		{ t: 'Z' },
	];
}

/** Clips the current space to the picture's outline shape (its box when it has none). */
export function clipToPictureShape(page: PdfVectorPage, look: PictureLook | undefined, box: Box) {
	tracePictureShape(page, look, box);
	page.op('W n');
}

/**
 * The outline shape's segments (the box's when it has none), turned by the camera when there is
 * one; `frame` is the picture's own box, which the camera's homography is measured on.
 */
function lookPath(look: PictureLook | undefined, box: Box, frame: Box): PathSegment[] {
	const path = pictureShapePath(look?.geometry, box) ?? boxPath(box);
	return look?.camera ? cameraSegments(path, look.camera, frame) : path;
}

/** Adds the outline shape's path, or the box as a rectangle. */
function tracePictureShape(
	page: PdfVectorPage,
	look: PictureLook | undefined,
	box: Box,
	frame = box,
): void {
	if (!look?.geometry && !look?.camera) page.rect(box.x, box.y, box.width, box.height);
	else for (const operator of pathOperators(lookPath(look, box, frame))) page.op(operator);
}

/**
 * The inner shadow, over the picture and clipped to its shape: everything outside the shape,
 * moved back along the shadow's direction and blurred, so the shadow lies inside the edges the
 * direction points to (as the SVG filter draws it, `shape-effect-filter.ts`).
 */
export function paintPictureInnerShadow(page: PdfVectorPage, look: PictureLook, box: Box): void {
	const shadow = look.innerShadow;
	const color = shadow && cssRgba(shadow.color);
	if (!shadow || !color) return;
	const margin = shadow.blur * 2 + Math.hypot(shadow.dx, shadow.dy) + 2;
	const ring = {
		x: -margin,
		y: -margin,
		width: box.width + margin * 2,
		height: box.height + margin * 2,
	};
	const inside = { x: 0, y: 0, width: box.width, height: box.height };
	const segments = [...boxPath(ring), ...lookPath(look, inside, inside)];
	page.save();
	clipToPictureShape(page, look, box);
	drawBlurredSilhouette(
		page,
		[{ segments, fill: 'evenodd', matrix: [1, 0, 0, 1, box.x - shadow.dx, box.y - shadow.dy] }],
		shadow.blur / 2,
		color,
		shadow.opacity,
	);
	page.restore();
}

/** The glow: the outline shape grown by half the radius and blurred, under the picture. */
export function paintPictureGlow(page: PdfVectorPage, look: PictureLook, box: Box): void {
	const glow = look.glow;
	const color = glow && cssRgba(glow.hex);
	if (!glow || !color) return;
	const half = glow.radiusPx / 2;
	const grown = {
		x: -half,
		y: -half,
		width: box.width + glow.radiusPx,
		height: box.height + half * 2,
	};
	const segments = lookPath(look, grown, { x: 0, y: 0, width: box.width, height: box.height });
	drawBlurredSilhouette(
		page,
		[{ segments, fill: 'nonzero', matrix: [1, 0, 0, 1, box.x, box.y] }],
		glow.radiusPx / 3,
		color,
		glow.alpha,
	);
}

/** Draws `resource` (already flipped and faded) as the reflection below the picture. */
export function paintPictureReflection(
	page: PdfVectorPage,
	look: PictureLook,
	box: Box,
	resource: PdfImageResource,
): void {
	const reflection = look.reflection;
	if (!reflection) return;
	const height = box.height * reflection.scaleY;
	if (!(height > 0)) return;
	page.save();
	page.concat([
		box.width,
		0,
		0,
		-height,
		box.x,
		box.y + box.height + reflection.distancePx + height,
	]);
	page.drawImage(resource);
	page.restore();
}

/** Strokes the border half its width outside the picture, round joined, as Word draws it. */
export function paintPictureOutline(page: PdfVectorPage, look: PictureLook, box: Box): void {
	const outline = look.outline;
	const color = outline && cssRgba(outline.hex);
	if (!outline || !color) return;
	const half = outline.widthPx / 2;
	const grown = {
		x: box.x - half,
		y: box.y - half,
		width: box.width + outline.widthPx,
		height: box.height + outline.widthPx,
	};
	const join = outline.join === 'miter' ? 0 : outline.join === 'bevel' ? 2 : 1;
	const dash = (outline.dash ?? '')
		.split(/[\s,]+/)
		.filter(Boolean)
		.map(Number)
		.filter((value) => Number.isFinite(value) && value >= 0);
	page.save();
	if (outline.alpha < 1) page.alpha(1, outline.alpha);
	page.strokeColor(color.r, color.g, color.b);
	page.lineStyle(outline.widthPx, 0, join, dash);
	tracePictureShape(page, look, grown, box);
	page.op('S');
	page.restore();
}
