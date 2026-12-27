import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { flattenSvgPath } from '../geometry/svg-path-flatten';
import type { VisioFillGradient, VisioShape, VisioStyle } from './model';
import { visioFillOutline } from './fill-outline';
import { parseVsdx } from './parser';
import evidence from './__fixtures__/custom-patterns-native.json';

type Rgb = [number, number, number];
interface Layer {
	/** Closed for a fill; a stroke reaches this far from the outline. */
	pen?: number;
	outlines: { x: number; y: number }[][];
	clip?: { x: number; y: number }[][];
	color: Rgb;
	opacity: number;
}
const rgb = (color: string): Rgb =>
	[1, 3, 5].map((at) => parseInt(color.slice(at, at + 2), 16)) as Rgb;
const flat = (path: string) => flattenSvgPath(path, 32);

/** What we lay out for a shape, lowest first. */
function layersOf(shape: VisioShape): Layer[] {
	const layers: Layer[] = [];
	const add = (path: string, style: VisioStyle, fill: boolean, line: boolean, clip?: string) => {
		const outlines = flat(path);
		const own = clip ? { clip: flat(clip) } : {};
		if (fill && style.fill !== 'none')
			layers.push({ ...own, outlines, color: rgb(style.fill), opacity: style.fillOpacity });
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
		(below, { outlines, clip, pen, color, opacity }) =>
			(clip && !inside(clip, x, y, true)) ||
			!(pen === undefined ? inside(outlines, x, y) : near(outlines, x, y, pen))
				? below
				: (below.map((v, i) => v + (color[i]! - v) * opacity) as Rgb),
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
