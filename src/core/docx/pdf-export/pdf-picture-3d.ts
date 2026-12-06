// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture's 3-D look in the Word PDF export, as Word 16 draws it (it rasterises 3-D pictures):
// the bevel shaded into the picture's samples with the shared bevel profiles and lighting
// (`drawingml/bevel-shading.ts`, which Visio's bevel filter is built from), and the camera turn as the
// samples warped through PowerPoint's measured camera homography (`drawingml/camera-homography`).
// DOM-free.
import {
	applyHomography,
	invertHomography,
	type Homography3,
} from '../../drawingml/camera-homography';
import type { DrawingPictureCrop } from '../../drawingml/picture-crop';
import type { PathSegment } from '../../pdf/write/pdf-path';
import type { PdfImageResource } from '../../pdf/write/pdf-vector';
import { bevelLight, bevelProfile, bevelHeightAt } from '../../drawingml/bevel-shading';
import type { PictureLook } from '../picture-look';

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** The most samples a warped picture keeps on its longer side. */
const MAX_SIDE = 2400;

/** The visible bitmap rectangle of a crop, in samples. */
function visible(raw: PdfImageResource, crop: DrawingPictureCrop | undefined) {
	const left = (crop?.cropLeft ?? 0) * raw.width;
	const top = (crop?.cropTop ?? 0) * raw.height;
	const width = Math.max(1e-6, (1 - (crop?.cropLeft ?? 0) - (crop?.cropRight ?? 0)) * raw.width);
	const height = Math.max(1e-6, (1 - (crop?.cropTop ?? 0) - (crop?.cropBottom ?? 0)) * raw.height);
	return { left, top, width, height };
}

/**
 * The bevel shaded into the samples of the drawn picture (`drawn` in px): within the bevel width of
 * each edge the surface follows the bevel's profile, and its brightness follows the light's angle
 * to the surface, relative to the flat face.
 */
export function bevelSamples(
	raw: PdfImageResource,
	crop: DrawingPictureCrop | undefined,
	drawn: { width: number; height: number },
	bevel: NonNullable<PictureLook['bevel']>,
): PdfImageResource {
	const channels = raw.data.length / (raw.width * raw.height);
	const view = visible(raw, crop);
	const points = bevelProfile(bevel.type);
	const light = bevelLight(1);
	const azimuth = (light.azimuth * Math.PI) / 180;
	const elevation = (light.elevation * Math.PI) / 180;
	const L = [
		Math.cos(elevation) * Math.cos(azimuth),
		Math.cos(elevation) * Math.sin(azimuth),
		Math.sin(elevation),
	] as const;
	const width = Math.max(1e-6, Math.min(bevel.widthPx, drawn.width / 2, drawn.height / 2));
	// A tenth of the bevel either side smooths the profile's straight pieces into a curve.
	const step = 0.1;
	const slopeAt = (t: number) =>
		((bevelHeightAt(points, Math.min(1, t + step)) - bevelHeightAt(points, Math.max(0, t - step))) /
			(Math.min(1, t + step) - Math.max(0, t - step))) *
		(bevel.heightPx / width);
	const data = new Uint8Array(raw.data);
	for (let y = 0; y < raw.height; y++) {
		const py = ((y + 0.5 - view.top) * drawn.height) / view.height;
		for (let x = 0; x < raw.width; x++) {
			const px = ((x + 0.5 - view.left) * drawn.width) / view.width;
			// The nearest edge and the direction into the picture from it.
			const edges: ReadonlyArray<readonly [number, number, number]> = [
				[px, 1, 0],
				[drawn.width - px, -1, 0],
				[py, 0, 1],
				[drawn.height - py, 0, -1],
			];
			let nearest = edges[0]!;
			for (const edge of edges) if (edge[0] < nearest[0]) nearest = edge;
			const t = nearest[0] / width;
			if (t >= 1 || t < 0) continue;
			const slope = slopeAt(t);
			const n = [-slope * nearest[1], -slope * nearest[2], 1];
			const length = Math.hypot(n[0]!, n[1]!, n[2]!);
			const lit = Math.max(0, (n[0]! * L[0] + n[1]! * L[1] + n[2]! * L[2]) / length);
			const factor = (light.ambient + light.diffuse * lit) / light.face;
			const index = (y * raw.width + x) * channels;
			for (let c = 0; c < channels; c++) {
				const value = data[index + c]!;
				data[index + c] =
					factor <= 1
						? Math.round(value * factor)
						: Math.round(value + (255 - value) * Math.min(1, factor - 1));
			}
		}
	}
	return { ...raw, data };
}

/** The unit-square bounds of a camera's picture: where its four corners land. */
export function cameraBounds(camera: Homography3): Box {
	const corners = [
		[0, 0],
		[1, 0],
		[1, 1],
		[0, 1],
	].map(([x, y]) => applyHomography(camera, { x: x!, y: y! }));
	const xs = corners.map((point) => point.x);
	const ys = corners.map((point) => point.y);
	const x = Math.min(...xs);
	const y = Math.min(...ys);
	return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
}

/** Path segments of the picture's frame (`frame` on the page) seen through the camera. */
export function cameraSegments(
	segments: readonly PathSegment[],
	camera: Homography3,
	frame: Box,
): PathSegment[] {
	const map = (x: number, y: number) => {
		const point = applyHomography(camera, {
			x: (x - frame.x) / (frame.width || 1),
			y: (y - frame.y) / (frame.height || 1),
		});
		return { x: frame.x + point.x * frame.width, y: frame.y + point.y * frame.height };
	};
	return segments.map((segment): PathSegment => {
		if (segment.t === 'Z') return segment;
		if (segment.t === 'C') {
			const a = map(segment.x1, segment.y1);
			const b = map(segment.x2, segment.y2);
			return { t: 'C', x1: a.x, y1: a.y, x2: b.x, y2: b.y, ...map(segment.x, segment.y) };
		}
		return { t: segment.t, ...map(segment.x, segment.y) };
	});
}

/**
 * The visible part of the picture warped through the camera, filling `cameraBounds` (transparent
 * outside the turned picture), at about the samples' own resolution.
 */
export function cameraSamples(
	raw: PdfImageResource,
	crop: DrawingPictureCrop | undefined,
	drawn: { width: number; height: number },
	camera: Homography3,
): PdfImageResource | undefined {
	const inverse = invertHomography(camera);
	if (!inverse) return undefined;
	const view = visible(raw, crop);
	const bounds = cameraBounds(camera);
	const density = Math.max(view.width / drawn.width, view.height / drawn.height, 0.5);
	let width = Math.max(1, Math.round(bounds.width * drawn.width * density));
	let height = Math.max(1, Math.round(bounds.height * drawn.height * density));
	const shrink = Math.min(1, MAX_SIDE / Math.max(width, height));
	width = Math.max(1, Math.round(width * shrink));
	height = Math.max(1, Math.round(height * shrink));
	const channels = raw.data.length / (raw.width * raw.height);
	const data = new Uint8Array(width * height * channels);
	const alpha = new Uint8Array(width * height);
	const sample = (sx: number, sy: number, c: number, plane: Uint8Array, stride: number) => {
		const x0 = Math.max(0, Math.min(raw.width - 1, Math.floor(sx)));
		const y0 = Math.max(0, Math.min(raw.height - 1, Math.floor(sy)));
		const x1 = Math.min(raw.width - 1, x0 + 1);
		const y1 = Math.min(raw.height - 1, y0 + 1);
		const fx = Math.max(0, Math.min(1, sx - x0));
		const fy = Math.max(0, Math.min(1, sy - y0));
		const at = (x: number, y: number) => plane[(y * raw.width + x) * stride + c]!;
		return (
			at(x0, y0) * (1 - fx) * (1 - fy) +
			at(x1, y0) * fx * (1 - fy) +
			at(x0, y1) * (1 - fx) * fy +
			at(x1, y1) * fx * fy
		);
	};
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const unit = applyHomography(inverse, {
				x: bounds.x + ((x + 0.5) / width) * bounds.width,
				y: bounds.y + ((y + 0.5) / height) * bounds.height,
			});
			if (unit.x < 0 || unit.x > 1 || unit.y < 0 || unit.y > 1) continue;
			const sx = view.left + unit.x * view.width - 0.5;
			const sy = view.top + unit.y * view.height - 0.5;
			const index = y * width + x;
			for (let c = 0; c < channels; c++)
				data[index * channels + c] = Math.round(sample(sx, sy, c, raw.data, channels));
			alpha[index] = raw.alpha ? Math.round(sample(sx, sy, 0, raw.alpha.data, 1)) : 255;
		}
	return {
		width,
		height,
		data,
		...(channels === 1 ? { colorSpace: 'DeviceGray' as const } : {}),
		alpha: { data: alpha },
	};
}
