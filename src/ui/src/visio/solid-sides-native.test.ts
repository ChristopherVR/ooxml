import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { convertSvgPage } from 'ooxml-core/pdf/write';
import { parseVsdx } from 'ooxml-core/visio';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/solid-sides-native.json';
import { prepareVisioCharts } from './chart-painter';
import { glowCoverage } from './glow-coverage.fixtures';
import { withCopies } from './pdf-copies';
import { renderPage } from './render-svg';
import { paintedAt } from './svg-paint.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/solid-sides-native.vsdx');
const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
await prepareVisioCharts(drawing);
const page = drawing.pages[0]!;
const { svg, dispose } = renderPage(drawing, page);
dispose();
const root = svg.querySelector(':scope > g[transform]')!;
const everyShape = page.shapes.flatMap((shape) => [shape, ...shape.children]);
const shapeOf = (name: string) =>
	root.querySelector(`[data-shape-id="${everyShape.find((shape) => shape.name === name)!.id}"]`)!;

describe('the sides and the effects of solids, against the picture Visio 16 exports of them', () => {
	it.each(Object.entries(native.colors))('paints %s in the same light', (name, places) => {
		const group = shapeOf(name);
		const off = places.map(([x, y, ...color]) => {
			const own = paintedAt(root, group, x!, y!);
			return Math.max(...own.map((value, channel) => Math.abs(value - color[channel]!)));
		});
		// Levels of 255. Walls with the light of the face are up to 129 off.
		expect(off.reduce((sum, value) => sum + value, 0) / off.length).toBeLessThan(10);
		expect(Math.max(...off)).toBeLessThan(40);
	});

	it.each(Object.entries(native.glows))('puts the %s around the back', (name, { at, grid }) => {
		const group = shapeOf(name);
		const opacity = glowCoverage(group.querySelector('[data-glow]')!, svg);
		const differences = grid.flatMap((line, down) =>
			[...line].flatMap((digit, across) => {
				const x = at[0]! + native.step * across,
					y = at[1]! - native.step * down;
				// Only what the shape itself does not cover.
				if (paintedAt(root, group, x, y)[1]! < 250) return [];
				const own = opacity(x, page.height - y),
					seen = (Number(digit) + 0.5) / 10;
				return own < 0.1 && digit === '0' ? [] : [Math.max(0, Math.abs(own - seen) - 0.05)];
			}),
		);
		expect(differences.length).toBeGreaterThan(20);
		expect(differences.reduce((sum, value) => sum + value, 0) / differences.length).toBeLessThan(
			0.08,
		);
	});

	it.each(Object.entries(native.soft))(
		'softens an edge only where Visio does: %s',
		(name, share) => {
			expect(!!shapeOf(name).querySelector('[filter]')).toBe(share > 0.05);
		},
	);

	it('softens a bevel in a PDF too, as the outline of its shape', () => {
		const upright = page.shapes.find(({ name }) => name === 'soft upright')!;
		const clear = { ...upright, id: '900', style: { ...upright.style, fillOpacity: 0.5 } };
		for (const shape of [upright, clear]) {
			const own = { ...page, shapes: [shape] };
			const drawn = renderPage({ ...drawing, pages: [own] }, own);
			drawn.dispose();
			const copy = withCopies(drawn.svg);
			const pixel = {
				width: 1,
				height: 1,
				data: new Uint8Array(3),
				alpha: { data: new Uint8Array(1) },
			};
			const images = new Map(
				[...copy.querySelectorAll('image')].map((image) => [image.getAttribute('href')!, pixel]),
			);
			expect(images.size).toBe(1);
			const { page: sheet, degraded } = convertSvgPage(copy, page.width, page.height, images);
			expect(degraded).toEqual([]);
			expect([...sheet!.groups.values()].some(({ mask }) => mask && 'image' in mask)).toBe(true);
		}
	});
});
