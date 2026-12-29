import { decodePng } from '../../drawingml/raster-decode';
import type { VisioFillGradient, VisioFillPattern, VisioGeometry, VisioStyle } from '../model';
import { visioRenderedGradientStops } from '../native-gradient-stops';
import type { Point2 } from '../solid-3d';
import type { Lit } from './light-rigs';
import { clamp, rgbOf, type Rgb } from './relief-paint';
import type { SolidShade } from './solid-paths';

export const hexOf = (color: Rgb): string =>
	`#${color
		.map((value) =>
			Math.round(255 * clamp(value))
				.toString(16)
				.padStart(2, '0'),
		)
		.join('')}`;
/** The color of a lit surface. */
export const litColor = (color: string, { times, plus }: Lit): string => {
	const own = rgbOf(color);
	return hexOf([0, 1, 2].map((c) => own[c]! * times[c]! + plus[c]!) as Rgb);
};

const litGradient = <G extends VisioFillGradient>(gradient: G, lit: Lit): G => ({
	...gradient,
	stops: gradient.stops.map((stop) => ({ ...stop, color: litColor(stop.color, lit) })),
});
/** The paint of a flat surface in the light. A tile of a hatch stays as it is. */
export function litStyle(style: VisioStyle, lit: Lit): VisioStyle {
	const { fill, fillGradient, lineGradient } = style;
	return {
		...style,
		fill: fill === 'none' ? fill : litColor(fill, lit),
		lineColor: litColor(style.lineColor, lit),
		...(fillGradient && { fillGradient: litGradient(fillGradient, lit) }),
		...(lineGradient && { lineGradient: litGradient(lineGradient, lit) }),
	};
}
/** The same for the repeats of the custom patterns of an outline. */
export function litGeometry(geometry: VisioGeometry, lit: Lit): VisioGeometry {
	const { pattern } = geometry;
	if (!pattern) return geometry;
	const paints = (list: typeof pattern.fill) =>
		list?.map((paint) => ({ ...paint, style: litStyle(paint.style, lit) }));
	const [fill, line, over] = [paints(pattern.fill), paints(pattern.line), paints(pattern.over)];
	return {
		...geometry,
		pattern: { ...pattern, ...(fill && { fill }), ...(line && { line }), ...(over && { over }) },
	};
}

/** Colors closer than this look like one. */
const SAME = 3 / 255;
/** A color that changes evenly over a face and comes closest to the `colors` at its corners. */
export function evenShade(
	corners: readonly Point2[],
	colors: readonly string[],
): SolidShade | undefined {
	const all = colors.map(rgbOf);
	const spread = [0, 1, 2].map((c) => {
		const own = all.map((color) => color[c]!);
		return Math.max(...own) - Math.min(...own);
	});
	if (Math.max(...spread) < SAME) return undefined;
	const mean = (of: (index: number) => number) =>
		corners.reduce((sum, _, index) => sum + of(index), 0) / corners.length;
	const [x, y] = [mean((i) => corners[i]!.x), mean((i) => corners[i]!.y)];
	const [xx, xy, yy] = [
		mean((i) => (corners[i]!.x - x) ** 2),
		mean((i) => (corners[i]!.x - x) * (corners[i]!.y - y)),
		mean((i) => (corners[i]!.y - y) ** 2),
	];
	const area = xx * yy - xy * xy;
	/** The plane through some values at the corners: its slopes, and its height in the middle. */
	const plane = (of: (index: number) => number) => {
		const [u, v] = [
			mean((i) => (corners[i]!.x - x) * of(i)),
			mean((i) => (corners[i]!.y - y) * of(i)),
		];
		return [(u * yy - v * xy) / area, (v * xx - u * xy) / area, mean(of)] as const;
	};
	const [dx, dy] = plane((i) => all[i]![0] + all[i]![1] + all[i]![2]);
	const steep = Math.hypot(dx, dy);
	// A face seen from its edge has no area.
	if (!(steep > 0 && steep < 1e6)) return undefined;
	const along = corners.map((p) => ((p.x - x) * dx + (p.y - y) * dy) / steep);
	const planes = [0, 1, 2].map((c) => plane((i) => all[i]![c]!));
	const [from, to] = [Math.min(...along), Math.max(...along)].map((far) => ({
		x: x + (far * dx) / steep,
		y: y + (far * dy) / steep,
	})) as [Point2, Point2];
	const colorAt = (p: Point2) =>
		hexOf(planes.map(([a, b, own]) => a * (p.x - x) + b * (p.y - y) + own) as Rgb);
	return { from, to, colors: [colorAt(from), colorAt(to)] };
}

/** Steps of the colors of a gradient. */
const SHADES = 256;
/** The color of a gradient at a place of a shape, or undefined for one whose places are not known here. */
export function gradientAt(
	gradient: VisioFillGradient,
	box: { x: number; y: number; width: number; height: number },
): ((x: number, y: number) => Rgb) | undefined {
	const stops = visioRenderedGradientStops(gradient)
		.map(({ offset, color }) => ({ offset, color: rgbOf(color) }))
		.sort((a, b) => a.offset - b.offset);
	if (!stops.length) return undefined;
	let next = 0;
	const shades = Array.from({ length: SHADES + 1 }, (_, i): Rgb => {
		const at = i / SHADES;
		while (next < stops.length && stops[next]!.offset <= at) next++;
		const [a, b] = [stops[Math.max(0, next - 1)]!, stops[Math.min(next, stops.length - 1)]!];
		const share = b.offset > a.offset ? clamp((at - a.offset) / (b.offset - a.offset)) : 0;
		return [0, 1, 2].map((c) => a.color[c]! + (b.color[c]! - a.color[c]!) * share) as Rgb;
	});
	const shade = (at: number) => shades[Math.round(clamp(at) * SHADES)]!;
	if (gradient.type === 'linear') {
		const { start, end, boundingBoxAngle: angle } = gradient;
		const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
		const long = dx * dx + dy * dy || 1;
		if (angle === undefined)
			return (x, y) => shade(((x - start[0]) * dx + (y - start[1]) * dy) / long);
		const [cos, sin] = [Math.cos((angle * Math.PI) / 180), Math.sin((angle * Math.PI) / 180)];
		return (x, y) => {
			const [u, v] = [(x - box.x) / box.width - 0.5, (y - box.y) / box.height - 0.5];
			const [px, py] = [cos * u + sin * v + 0.5, cos * v - sin * u + 0.5];
			return shade(((px - start[0]) * dx + (py - start[1]) * dy) / long);
		};
	}
	if (gradient.type === 'radial') {
		const { center, radius, radiusY = radius, coordinateSpace } = gradient;
		return (x, y) => {
			const [px, py] =
				coordinateSpace === 'local' ? [x, y] : [(x - box.x) / box.width, (y - box.y) / box.height];
			return shade(Math.hypot((px - center[0]) / radius, (py - center[1]) / radiusY));
		};
	}
	return undefined;
}
/** The color of a hatch at a place of a shape, whose tiles start at its upper left corner. */
export function hatchAt({
	bytes,
	width,
	height,
}: VisioFillPattern): ((x: number, y: number) => readonly number[]) | undefined {
	const tile = decodePng(bytes);
	if (!tile) return undefined;
	const { width: columns, height: rows, rgb, alpha } = tile;
	const colors = Array.from({ length: columns * rows }, (_, i) => [
		rgb[3 * i]! / 255,
		rgb[3 * i + 1]! / 255,
		rgb[3 * i + 2]! / 255,
		alpha ? alpha[i]! / 255 : 1,
	]);
	const at = (place: number, count: number) => {
		const index = Math.floor(place * count) % count;
		return index < 0 ? index + count : index;
	};
	return (x, y) => colors[at(-y / height, rows) * columns + at(x / width, columns)]!;
}
/** What stands for all colors of a fill: that of the middle of a gradient, or between two of a hatch. */
export function meanColor({
	fill,
	fillGradient,
	fillPattern,
	fillBackgroundColor,
}: VisioStyle): string {
	if (!fillGradient && !fillPattern) return fill;
	if (!fillGradient) {
		const [a, b] = [rgbOf(fill), rgbOf(fillBackgroundColor ?? fill)];
		return hexOf([0, 1, 2].map((c) => (a[c]! + b[c]!) / 2) as Rgb);
	}
	const { stops } = fillGradient;
	const colors = stops.map((stop) => rgbOf(stop.color));
	return hexOf(
		[0, 1, 2].map((c) => colors.reduce((sum, own) => sum + own[c]!, 0) / colors.length) as Rgb,
	);
}
