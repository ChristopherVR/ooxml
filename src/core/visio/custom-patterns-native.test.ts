import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { flattenSvgPath } from '../geometry/svg-path-flatten';
import type { VisioFillGradient, VisioShape, VisioStyle } from './model';
import { decodePng } from '../drawingml/raster-decode';
import { invertAffine } from '../geometry/affine-point';
import { visioFillOutline } from './fill-outline';
import { gradientAt } from './relief/solid-paint';
import { visioPictureTone } from './ui';
import { parseVsdx } from './parser';
import evidence from './__fixtures__/custom-patterns-native.json';
import parts from './__fixtures__/pattern-parts-native.json';

type Rgb = [number, number, number];
interface Layer {
	/** Closed for a fill; a stroke reaches this far from the outline. */
	pen?: number;
	outlines: { x: number; y: number }[][];
	clip?: { x: number; y: number }[][];
	color: Rgb;
	opacity: number;
	/** The color of a gradient or a picture there, or undefined where it is clear. */
	at?: ((x: number, y: number) => Rgb | undefined) | undefined;
}
const rgb = (color: string): Rgb =>
	[1, 3, 5].map((at) => parseInt(color.slice(at, at + 2), 16)) as Rgb;
const flat = (path: string) => flattenSvgPath(path, 32);

const bytes = (color: readonly number[]) => color.slice(0, 3).map((v) => v * 255) as Rgb;
/** A gradient or a picture at places of a shape. */
function paintOf({ fillGradient: gradient, fillPattern: picture }: VisioStyle, outline: string) {
	if (gradient?.type === 'regions') {
		const points = flat(outline).flat();
		const [xs, ys] = [points.map(({ x }) => x), points.map(({ y }) => y)];
		const [left, bottom] = [Math.min(...xs), Math.min(...ys)];
		const [width, height] = [Math.max(...xs) - left, Math.max(...ys) - bottom];
		return (x: number, y: number) => {
			const [u, v] = [(x - left) / width, (y - bottom) / height];
			const region = gradient.regions.find(({ points }) =>
				inside([points.map(([px, py]) => ({ x: px, y: py }))], u, v),
			);
			if (!region) return undefined;
			const { start, end } = region;
			const own = { type: 'linear' as const, start, end, stops: gradient.stops };
			return bytes(gradientAt(own, { x: 0, y: 0, width: 1, height: 1 })!(u, v));
		};
	}
	if (gradient) {
		const { stops } = gradient;
		const shade = gradientAt(gradient, { x: 0, y: 0, width: 1, height: 1 })!;
		return (x: number, y: number) => {
			if (gradient.type === 'radial' && stops.at(-1)!.opacity === 0) {
				const [cx, cy] = gradient.center;
				const { radius, radiusY = radius } = gradient;
				if (Math.hypot((x - cx) / radius, (y - cy) / radiusY) > 1) return undefined;
			}
			return bytes(shade(x, y));
		};
	}
	if (!picture?.place) return undefined;
	const image = decodePng(picture.bytes)!;
	const [a, b, c, d, e, f] = invertAffine(picture.place)!;
	const tone = visioPictureTone(picture);
	return (x: number, y: number) => {
		const [u, v] = [(a * x + c * y + e) / picture.width, (b * x + d * y + f) / picture.height];
		const column = Math.floor((u - Math.floor(u)) * image.width);
		const row = Math.floor((1 - v + Math.floor(v)) * image.height);
		const from = 3 * (row * image.width + column);
		return Array.from(image.rgb.subarray(from, from + 3), (value) =>
			tone
				? 255 *
					Math.max(0, Math.min(1, (value / 255) * tone.slope + tone.intercept)) ** tone.exponent
				: value,
		) as Rgb;
	};
}

/** What we lay out for a shape, lowest first. */
function layersOf(shape: VisioShape): Layer[] {
	const layers: Layer[] = [];
	const add = (path: string, style: VisioStyle, fill: boolean, line: boolean, clip?: string) => {
		const outlines = flat(path);
		const own = clip ? { clip: flat(clip) } : {};
		if (fill && style.fill !== 'none')
			layers.push({
				...own,
				outlines,
				color: rgb(style.fill),
				opacity: style.fillOpacity,
				at: paintOf(style, path),
			});
		if (line && style.linePattern)
			layers.push({
				...own,
				outlines,
				pen: style.lineWidth / 2,
				color: rgb(style.lineColor),
				opacity: style.lineOpacity,
			});
	};
	// The first filled section carries the pattern of all of them, which are one area.
	const filled = shape.geometry.filter(({ fill }) => fill);
	const area = filled.map(({ path }) => visioFillOutline(path)).join(' ');
	const patterned = filled[0]?.pattern?.fill;
	for (const paint of patterned ?? []) add(paint.path, paint.style, true, true, area);
	for (const { path, fill, stroke, pattern } of shape.geometry) {
		add(pattern?.path ?? path, shape.style, fill && !patterned, stroke && !pattern?.line);
		for (const paint of [...(pattern?.line ?? []), ...(pattern?.over ?? [])])
			add(paint.path, paint.style, true, true);
	}
	return layers;
}

function inside(outlines: Layer['outlines'], x: number, y: number, evenOdd = false): boolean {
	let winding = 0,
		crossings = 0;
	for (const outline of outlines)
		for (const [i, a] of outline.entries()) {
			const b = outline[(i + 1) % outline.length]!;
			if (a.y <= y === b.y <= y) continue;
			if (a.x + ((y - a.y) / (b.y - a.y)) * (b.x - a.x) > x) {
				winding += b.y > a.y ? 1 : -1;
				crossings++;
			}
		}
	return evenOdd ? crossings % 2 === 1 : winding !== 0;
}
const near = (outlines: Layer['outlines'], x: number, y: number, reach: number): boolean =>
	outlines.some((outline) =>
		outline.slice(1).some((b, i) => {
			const a = outline[i]!;
			const [dx, dy] = [b.x - a.x, b.y - a.y];
			const t = ((x - a.x) * dx + (y - a.y) * dy) / (dx * dx + dy * dy || 1);
			const at = Math.max(0, Math.min(1, t));
			return Math.hypot(a.x + dx * at - x, a.y + dy * at - y) <= reach;
		}),
	);
const colorAt = (layers: readonly Layer[], x: number, y: number): Rgb =>
	layers.reduce<Rgb>(
		(below, { outlines, clip, pen, color, opacity, at }) => {
			if (
				(clip && !inside(clip, x, y, true)) ||
				!(pen === undefined ? inside(outlines, x, y) : near(outlines, x, y, pen))
			)
				return below;
			const own = at ? at(x, y) : color;
			return own ? (below.map((v, i) => v + (own[i]! - v) * opacity) as Rgb) : below;
		},
		[255, 255, 255],
	);

const palette = new Map(Object.entries(evidence.palette));
/** Share of the ink samples that Visio's export and our layout colour differently. */
function difference(shape: VisioShape, row: (typeof evidence.cases)[0]): number {
	const layers = layersOf(shape);
	const [a, b, c, d, e, f] = shape.transform;
	const size = a * d - b * c;
	let ink = 0,
		wrong = 0;
	for (const [r, letters] of row.rows.split('/').entries())
		for (const [column, letter] of [...letters].entries()) {
			const expected = palette.get(letter);
			if (!expected) continue;
			const x = row.origin[0]! - 0.2 + column * evidence.step - e,
				y = row.origin[1]! - 0.15 + (24 - r) * evidence.step - f;
			// Within three pixels: the samples lie on whole pixels.
			const matches = [0, 0.01, -0.01].some((dx) =>
				[0, 0.01, -0.01].some((dy) => {
					const [px, py] = [x + dx, y + dy];
					return colorAt(layers, (d * px - c * py) / size, (a * py - b * px) / size).every(
						(v, i) => Math.abs(v - expected[i]!) <= 6,
					);
				}),
			);
			if (letter !== '.') ink++;
			if (!matches) wrong++;
		}
	return wrong / ink;
}

/** Differences that are left: where a closed line starts, and which repeat is on top in a corner. */
const LEFT: Record<string, number> = { 'tiled closed parts': 0.02, 'stretched closed parts': 0.07 };

describe('custom patterns against the Visio 16 PNG export', async () => {
	const url = new URL('./__fixtures__/custom-patterns-native.vsdx', import.meta.url);
	const model = await parseVsdx(new Uint8Array(readFileSync(url)));
	const find = (name: string) =>
		model.pages.flatMap((page) => page.shapes).find((shape) => shape.nameU === name)!;

	it.each(evidence.cases.filter(({ name }) => !name.startsWith('tube')))(
		'$name has the same colours in the same places',
		(row) => {
			expect(difference(find(row.name), row)).toBeLessThan(LEFT[row.name] ?? 0.01);
		},
	);
	it('fits a gradient of its own to each repeat, across the line', () => {
		const line = find('tube straight').geometry[0]!.pattern!.line!;
		expect(line).toHaveLength(3);
		for (const { style } of line) {
			const gradient = style.fillGradient as Extract<VisioFillGradient, { type: 'linear' }>;
			expect([gradient.start, gradient.end]).toEqual([
				[0.5, 1],
				[0.5, 0],
			]);
			expect(gradient.stops[0]!.color).toBe('#ff0000');
			expect(gradient.stops.at(-1)!.color).toBe('#ff0000');
		}
	});
	it('says so when the master of a pattern is missing, and only then', () => {
		const about = model.diagnostics.map(({ code, message }) => [code, message]);
		expect(about.filter(([, message]) => message!.includes('custom')).sort()).toEqual([
			[
				'unsupported-custom-line-end',
				'A custom line end is not drawn: its master is missing; the line is shown without it.',
			],
			[
				'unsupported-custom-line-pattern',
				'A custom line pattern is not drawn: its master is missing; a solid line is shown.',
			],
			[
				'unsupported-fill-pattern',
				'A custom fill pattern is not drawn: its master is missing; the foreground color is shown.',
			],
		]);
		for (const name of ['line gone', 'end gone', 'fill gone'])
			expect(find(name).geometry[0]!.pattern).toBeUndefined();
	});
});

describe('pictures, gradients and arrowheads in custom patterns against the Visio 16 PNG export', async () => {
	const url = new URL('./__fixtures__/pattern-parts-native.vsdx', import.meta.url);
	const model = await parseVsdx(new Uint8Array(readFileSync(url)));
	const { shapes } = model.pages[0]!;
	const solid = /(turned|far|beveled)$/;

	// The browser test covers those in 3-D (`e2e/visio/solids-native.spec.ts`).
	// Nowhere is gradient 26 even enough to compare.
	it.each(
		Object.entries(parts.colors).filter(([name]) => !solid.test(name) && name !== 'gradient 26'),
	)('%s has the same colours in the same places', (name, places) => {
		const shape = shapes.find((own) => own.name === name)!;
		const layers = layersOf(shape);
		const back = invertAffine(shape.transform)!;
		const off = places.map(([x, y, ...color]) => {
			const [px, py] = [
				back[0] * x! + back[2] * y! + back[4],
				back[1] * x! + back[3] * y! + back[5],
			];
			const own = colorAt(layers, px, py);
			return Math.max(...own.map((v, i) => Math.abs(v - color[i]!)));
		});
		expect(places.length).toBeGreaterThan(8);
		expect(off.filter((value) => value > 24)).toEqual([]);
		expect(off.reduce((sum, value) => sum + value, 0) / off.length).toBeLessThan(6);
	});
	it.each(Object.entries(parts.cuts))('%s cuts its lines back as far', (name, ends) => {
		const layers = layersOf(shapes.find((own) => own.name === name)!);
		const painted = (y: number) => {
			const places = Array.from({ length: 1300 }, (_, i) => 0.05 + i / 1000).filter(
				(x) => colorAt(layers, x, y)[1] < 128,
			);
			return [places[0]!, places.at(-1)!];
		};
		// A head takes four to twenty times as much.
		[...painted(0.7), ...painted(0.3)].forEach((end, i) =>
			expect(Math.abs(end - ends[i]!)).toBeLessThan(0.02),
		);
	});
	it('has nothing to say about what it draws as Visio does', () => {
		const about = model.diagnostics.filter(({ code }) => code.includes('custom-pattern'));
		expect(about.map(({ message }) => message)).toEqual([]);
	});
});
