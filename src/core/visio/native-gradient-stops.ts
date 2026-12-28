import type {
	VisioFillGradient,
	VisioGradientPaint,
	VisioGradientRegion,
	VisioRadialGradient,
	VisioRegionGradient,
	VisioStyle,
} from './model';
import { hexToRgbChannels } from '../color/color-primitives';
import { sigmaGradientStops } from '../color/sigma-gradient-stops';
import { VISIO_SIGMA_FACTORS } from './native-gradient-curve';
import { linearGradientEndpoints } from './theme-gradient';

export function canUseVisioSigmaInterpolation(paint: VisioGradientPaint): boolean {
	return (
		paint.stops.length === 2 &&
		paint.stops[0]?.offset === 0 &&
		paint.stops[1]?.offset === 1 &&
		paint.stops.every(
			(stop) =>
				stop.opacity === 1 && typeof stop.color === 'string' && !!hexToRgbChannels(stop.color),
		)
	);
}

/** Native sigma sampling expands paint only, never the saved ShapeSheet rows. */
export function visioRenderedGradientStopCount(paint: VisioGradientPaint): number {
	return paint.interpolation === 'sigma-gamma22' ? VISIO_SIGMA_FACTORS.length : paint.stops.length;
}

export function visioRenderedGradientStops(paint: VisioGradientPaint): VisioGradientPaint['stops'] {
	if (paint.interpolation !== 'sigma-gamma22') return paint.stops;
	if (!canUseVisioSigmaInterpolation(paint))
		throw new Error('The scene has invalid native gradient interpolation.');
	return sigmaGradientStops(paint.stops)!;
}

/**
 * Counts the stops a drawing's gradients are written with. The renderer writes a sampled list once
 * and lets every gradient with the same two colors refer to it; saved stops stay in each gradient.
 */
export class VisioGradientStopCounter {
	#sampled = new Set<string>();
	/** Stops to add for `instances` gradients painting with `paint`. A reference counts as one. */
	add(paint: VisioGradientPaint, instances: number): number {
		if (paint.interpolation !== 'sigma-gamma22') return paint.stops.length * instances;
		return this.addSampled(paint) + instances;
	}
	/** Stops of the sampled list `paint` needs; 0 when it has none or an earlier paint wrote it. */
	addSampled(paint: VisioGradientPaint): number {
		if (paint.interpolation !== 'sigma-gamma22') return 0;
		const key = visioSampledStopsKey(paint);
		if (this.#sampled.has(key)) return 0;
		this.#sampled.add(key);
		return visioRenderedGradientStopCount(paint);
	}
}

/** The same for all paints that sample the same two colors. */
export function visioSampledStopsKey(paint: VisioGradientPaint): string {
	return paint.stops.map((stop) => stop.color.toLowerCase()).join('|');
}

/**
 * Native raster stroke paint projects through physical bounds including line width: half of it on each
 * side with round line ends, and all of it with flat and extended ones (`line-gradient-ends-native.md`).
 * Arrowheads widen them on every side, by as far as they reach (`line-gradient-arrows-native.md`).
 */
export function visioStrokeGradient(
	source: VisioFillGradient | undefined,
	lineWidth: number,
	/** The shape's size, for a gradient that does not say what it spans. */
	size?: readonly [number, number],
	lineCap: VisioStyle['lineCap'] = 'round',
	/** How far the arrowheads reach (`visioArrowReach`). */
	reach = 0,
): VisioFillGradient | undefined {
	const margin = source?.inside
		? 0
		: Math.max(reach, lineCap === 'round' ? lineWidth / 2 : lineWidth);
	if (source && source.type !== 'linear') return strokeArea(source, margin);
	let gradient = source;
	const spanned = gradient?.bounds ?? (size && [0, 0, ...size]);
	if (gradient?.boundingBoxAngle !== undefined && spanned) {
		const { boundingBoxAngle, bounds: _, ...physical } = gradient;
		const [x, y, width, height] = spanned;
		const [left, bottom] = [x! - margin, y! - margin];
		const endpoints = linearGradientEndpoints(
			width! + 2 * margin,
			height! + 2 * margin,
			-boundingBoxAngle * 60_000,
		);
		return {
			...physical,
			start: [endpoints.start[0] + left, endpoints.start[1] + bottom],
			end: [endpoints.end[0] + left, endpoints.end[1] + bottom],
		};
	}
	if (gradient && gradient.boundingBoxAngle === undefined) {
		const dx = gradient.end[0] - gradient.start[0],
			dy = gradient.end[1] - gradient.start[1],
			length = Math.hypot(dx, dy);
		if (length > 0)
			gradient = {
				...gradient,
				start: [
					gradient.start[0] - (dx / length) * margin,
					gradient.start[1] - (dy / length) * margin,
				],
				end: [gradient.end[0] + (dx / length) * margin, gradient.end[1] + (dy / length) * margin],
			};
	}
	return gradient;
}

/** A radial or rectangular gradient over what a line covers. */
function strokeArea(
	gradient: VisioRadialGradient | VisioRegionGradient,
	margin: number,
): VisioFillGradient {
	if (!gradient.bounds) return gradient;
	const [x, y, width, height] = gradient.bounds;
	const area = [x - margin, y - margin, width + 2 * margin, height + 2 * margin] as const;
	if (gradient.type === 'regions')
		return gradient.inside ? mirrored(gradient, gradient.bounds) : { ...gradient, bounds: area };
	const { bounds: _, inside, ...paint } = gradient;
	const [cx, cy] = paint.center;
	const [across, up] = [area[2], area[3]];
	const placed: VisioRadialGradient = {
		...paint,
		coordinateSpace: 'local',
		center: [area[0] + cx * across, area[1] + cy * up],
		radius: Math.hypot(Math.max(cx, 1 - cx) * across, Math.max(cy, 1 - cy) * up),
	};
	if (!inside) return placed;
	const { interpolation: _i, ...clipped } = placed;
	const stops = [...visioRenderedGradientStops(placed)];
	// Beside a fill gradient the ends of a straight line go back through the colors.
	if (Math.min(width, height) < 1e-9)
		return {
			...clipped,
			radius: 2 * placed.radius,
			stops: [
				...stops.map((stop) => ({ ...stop, offset: stop.offset / 2 })),
				...stops.reverse().map((stop) => ({ ...stop, offset: 1 - stop.offset / 2 })),
			],
		};
	// Any other line ends where the gradient does.
	const last = stops.pop()!;
	const edge = Math.max(stops.at(-1)?.offset ?? 0, Math.min(last.offset, 1 - 1e-4));
	return {
		...clipped,
		stops: [...stops, { ...last, offset: edge }, { ...last, offset: 1, opacity: 0 }],
	};
}

/** A rectangular gradient that its mirror images continue on every side: as one tile of two by two. */
function mirrored(
	gradient: VisioRegionGradient,
	[x, y, width, height]: NonNullable<VisioRegionGradient['bounds']>,
): VisioRegionGradient {
	const image = (region: VisioGradientRegion, across: boolean, up: boolean) => {
		const angle = (across ? 180 - region.angle : region.angle) * (up ? -1 : 1);
		return {
			...region,
			angle: ((angle % 360) + 360) % 360,
			points: region.points.map(
				([px, py]) => [across ? 1 - px / 2 : px / 2, up ? 1 - py / 2 : py / 2] as const,
			),
		};
	};
	return {
		...gradient,
		bounds: [x, y, 2 * width, 2 * height],
		regions: gradient.regions.flatMap((region) =>
			[false, true].flatMap((across) => [false, true].map((up) => image(region, across, up))),
		),
	};
}
