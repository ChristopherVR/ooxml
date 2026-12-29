import { sigmaGradientStops } from '../color/sigma-gradient-stops';
import { NO_BOX, type Box, type Outline } from './custom-pattern-outline';
import type { PatternItem } from './custom-pattern-source';
import { legacyFillGradient } from './legacy-fill-gradient';
import type { VisioFillGradient, VisioLinearGradient } from './model';
import { radialFillGradient } from './radial-fill-gradient';
import { number } from './sheet';
import { linearGradientEndpoints } from './theme-gradient';

type Stops = VisioLinearGradient['stops'];
/** The most stops a scene allows one gradient. */
const MAX_STOPS = 128;

/** Stops along the curve Visio uses between two opaque colours, with `steps` pieces to each. */
function eased(stops: Stops, steps: number): Stops {
	return stops.flatMap((stop, index) => {
		const next = stops[index + 1];
		const curve =
			next &&
			steps > 1 &&
			sigmaGradientStops([
				{ ...stop, offset: 0 },
				{ ...next, offset: 1 },
			]);
		if (!curve) return [stop];
		return Array.from({ length: steps }, (_, i) => {
			const { color, offset } = curve[Math.round((i * 255) / steps)]!;
			return { color, opacity: 1, offset: stop.offset + (next.offset - stop.offset) * offset };
		});
	});
}

/** Repeats a gradient back and forth across a box, as Visio does with a classic one. */
function mirrored(
	gradient: VisioLinearGradient,
	box: Box,
	leastSteps: number,
): VisioLinearGradient | undefined {
	const [x, y] = gradient.start;
	const [dx, dy] = [gradient.end[0] - x, gradient.end[1] - y];
	const length = dx * dx + dy * dy;
	if (!(length > 0)) return undefined;
	const along = [box[0], box[2]].flatMap((px) =>
		[box[1], box[3]].map((py) => ((px - x) * dx + (py - y) * dy) / length),
	);
	const first = Math.floor(Math.min(...along) + 1e-6),
		last = Math.max(first + 1, Math.ceil(Math.max(...along) - 1e-6));
	const count = last - first;
	const pieces = gradient.stops.length - 1;
	const room = Math.floor((MAX_STOPS - 1) / count / pieces);
	if (!(room >= leastSteps)) return undefined;
	// Between three colours (a classic gradient with a middle one) Visio mixes evenly.
	const forward = eased(gradient.stops, pieces > 1 ? 1 : Math.min(16, room));
	const back = [...forward].reverse().map((stop) => ({ ...stop, offset: 1 - stop.offset }));
	const stops: Stops = [];
	for (let i = 0; i < count; i++)
		// Each period starts with the colour the one before ends with.
		for (const stop of ((first + i) % 2 ? back : forward).slice(i ? 1 : 0))
			stops.push({ ...stop, offset: (i + stop.offset) / count });
	return {
		type: 'linear',
		start: [x + dx * first, y + dy * first],
		end: [x + dx * last, y + dy * last],
		stops,
	};
}

const union = (boxes: readonly Outline[]): Box =>
	boxes.reduce<Box>(
		(all, { box }) => [
			Math.min(all[0], box[0]),
			Math.min(all[1], box[1]),
			Math.max(all[2], box[2]),
			Math.max(all[3], box[3]),
		],
		NO_BOX,
	);

/** Repeats of an item that share one gradient, or one colour where it repeats too finely. */
export interface GradientPart {
	parts: readonly Outline[];
	gradient?: VisioFillGradient;
	color?: { color: string; opacity: number };
	approximate?: boolean;
}

/**
 * A classic gradient (FillPattern 25 to 40) lies still in the shape's own axes, whatever happens to
 * the pattern. It has the item's own size at the page's scale.
 */
export function classicGradient(
	item: PatternItem,
	parts: readonly Outline[],
	pageScale: number,
	recolor: (stop: { color: string; opacity: number }) => { color: string; opacity: number },
	/** The shape is drawn in 3-D. */
	solid = false,
): GradientPart[] | undefined {
	const { style, cells } = item;
	const source = legacyFillGradient(
		cells,
		item.width * pageScale,
		item.height * pageScale,
		(name) => (name === 'FillForegnd' ? style.fill : (style.fillBackgroundColor ?? '#ffffff')),
	);
	if (!source) return undefined;
	const stops = source.stops.map((stop) => ({ offset: stop.offset, ...recolor(stop) }));
	const average = eased(stops, 16)[8] ?? stops[0]!;
	if (source.type === 'radial') {
		const size = [item.width * pageScale, item.height * pageScale] as const;
		return (
			roundTiles(parts, source, size, stops, solid) ?? [
				{ parts, color: average, approximate: true },
			]
		);
	}
	if (source.type !== 'linear') {
		if (parts.length > MAX_FITTED) return [{ parts, color: average, approximate: true }];
		// The whole curve would be hundreds of stops to each repeat.
		const { interpolation, ...rest } = source;
		const gradient = { ...rest, stops: interpolation ? eased(stops, 4) : stops };
		return parts.map((part) => ({ parts: [part], gradient }));
	}
	const { interpolation: _, ...plain } = source;
	const split = (some: readonly Outline[], depth: number): GradientPart[] => {
		const last = depth === 0 || some.length < 2;
		const gradient = mirrored({ ...plain, stops }, union(some), last ? 1 : 4);
		if (gradient) return [{ parts: some, gradient }];
		if (last) return [{ parts: some, color: average, approximate: true }];
		const middle = some.length >> 1;
		return [...split(some.slice(0, middle), depth - 1), ...split(some.slice(middle), depth - 1)];
	};
	return split(parts, 5);
}

/**
 * A round gradient (36 to 40) is a disc that repeats in rows and columns with nothing in between. Its
 * colors end at the far sides of the item, and the disc goes on to the far corner. On a shape in 3-D there
 * is one disc, and all around it has its last color.
 */
function roundTiles(
	parts: readonly Outline[],
	{ center, radius }: Extract<VisioFillGradient, { type: 'radial' }>,
	[width, height]: readonly [number, number],
	stops: Stops,
	solid: boolean,
): GradientPart[] | undefined {
	const [x, y] = [center[0] * width, center[1] * height];
	const [rx, ry] = [radius * width * Math.SQRT2, radius * height * Math.SQRT2];
	if (solid) {
		const [across, up] = [radius * width, radius * height];
		const gradient = {
			type: 'radial' as const,
			coordinateSpace: 'local' as const,
			center: [x, y] as const,
			radius: across,
			...(up === across ? {} : { radiusY: up }),
			stops,
		};
		return [{ parts, gradient }];
	}
	const edge = { ...stops.at(-1)!, offset: 0.9995 };
	const disc: Stops = [
		...stops.map((stop) => ({ ...stop, offset: stop.offset * Math.SQRT1_2 })),
		edge,
		// Not at once: a PDF would go on with the color before.
		{ ...edge, offset: 1, opacity: 0 },
	];
	/** The parts in each disc's own box. */
	const tiles = new Map<string, { center: readonly [number, number]; parts: Outline[] }>();
	let count = 0;
	for (const part of parts) {
		const [left, bottom, right, top] = part.box;
		const [i0, i1] = [left, right].map((at) => Math.round((at - x) / (2 * rx))) as [number, number];
		const [j0, j1] = [bottom, top].map((at) => Math.round((at - y) / (2 * ry))) as [number, number];
		count += (i1 - i0 + 1) * (j1 - j0 + 1);
		if (!(count <= 4 * MAX_FITTED)) return undefined;
		for (let i = i0; i <= i1; i++)
			for (let j = j0; j <= j1; j++) {
				const key = `${i} ${j}`;
				const tile = tiles.get(key) ?? { center: [x + 2 * i * rx, y + 2 * j * ry], parts: [] };
				tile.parts.push(part);
				tiles.set(key, tile);
			}
	}
	if (tiles.size > MAX_FITTED) return undefined;
	return [...tiles.values()].map((tile) => ({
		parts: tile.parts,
		gradient: {
			type: 'radial',
			coordinateSpace: 'local',
			center: tile.center,
			radius: rx,
			...(ry === rx ? {} : { radiusY: ry }),
			stops: disc,
		},
	}));
}

/** The most repeats with a gradient each; more are drawn in one colour. */
export const MAX_FITTED = 700;

/** A gradient with stops of its own is fitted to the outline of each repeat. */
export function fittedGradient(
	{ cells }: PatternItem,
	source: VisioFillGradient,
	parts: readonly Outline[],
): GradientPart[] {
	if (parts.length > MAX_FITTED) {
		const middle = source.stops[source.stops.length >> 1]!;
		return [{ parts, color: middle, approximate: true }];
	}
	const direction = number(cells, 'FillGradientDir', 0);
	return parts.map((part) => ({
		parts: [part],
		gradient: fitted(source, part.box, direction),
		...(source.type === 'regions' ? { approximate: true } : {}),
	}));
}

function fitted(source: VisioFillGradient, box: Box, direction: number): VisioFillGradient {
	const { interpolation, ...gradient } = source;
	if (interpolation) gradient.stops = eased(gradient.stops, 16);
	if (gradient.type === 'radial') {
		const [width, height] = [box[2] - box[0], box[3] - box[1]];
		const round = radialFillGradient(direction, gradient.stops, [width, height]);
		if (!round || !(round.radius > 0)) return gradient;
		return { ...round, center: [round.center[0] + box[0], round.center[1] + box[1]] };
	}
	if (gradient.type !== 'linear' || gradient.boundingBoxAngle !== undefined) return gradient;
	const dx = gradient.end[0] - gradient.start[0],
		dy = gradient.end[1] - gradient.start[1];
	const length = Math.hypot(dx, dy);
	if (!(length > 0)) return gradient;
	const [x, y] = [dx / length, dy / length];
	// Along an edge the ends are the same share of every box, so the repeats can use one gradient.
	if (Math.abs(x * y) < 1e-9)
		return {
			...gradient,
			start: [0.5 - Math.round(x) / 2, 0.5 - Math.round(y) / 2],
			end: [0.5 + Math.round(x) / 2, 0.5 + Math.round(y) / 2],
			boundingBoxAngle: 0,
		};
	const ends = linearGradientEndpoints(
		box[2] - box[0],
		box[3] - box[1],
		(-Math.atan2(y, x) * 180 * 60_000) / Math.PI,
	);
	return {
		...gradient,
		start: [ends.start[0] + box[0], ends.start[1] + box[1]],
		end: [ends.end[0] + box[0], ends.end[1] + box[1]],
	};
}
