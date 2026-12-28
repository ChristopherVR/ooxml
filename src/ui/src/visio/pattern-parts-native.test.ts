import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { readVisioTransform } from 'ooxml-core/visio/ui';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/pattern-parts-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { paintedAt } from './svg-paint.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/pattern-parts-native.vsdx');
describe('custom patterns on shapes in 3-D, against the picture Visio 16 exports of them', async () => {
	const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const { svg, dispose } = renderPage(drawing, page);
	dispose();
	const root = svg.querySelector(':scope > g[transform]')!;
	const groupOf = (name: string) =>
		root.querySelector(
			`[data-shape-id="${page.shapes.find((shape) => shape.name === name)!.id}"]`,
		)!;

	it.each(['beyond turned', 'beyond far', 'bent turned', 'bent far'] as const)(
		'lays %s on the shape',
		(name) => {
			const wrong = native.colors[name].filter(([x, y, ...color]) => {
				const own = paintedAt(root, groupOf(name), x!, y!);
				return own.some((value, channel) => Math.abs(value - color[channel]!) > 20);
			});
			// Where a closed line starts, Visio has another repeat on top.
			expect(wrong.length).toBeLessThan(name.startsWith('bent') ? 2 : 1);
		},
	);
	it('gives each repeat of a gradient or a picture a place of its own in a perspective', () => {
		for (const name of ['picture far', 'gradient 25 far', 'gradient 31 far']) {
			const nodes = [...groupOf(name).querySelectorAll('[clip-path][fill^="url("]')];
			const places = new Set(nodes.map((node) => node.getAttribute('transform')));
			expect([name, places.size]).toEqual([name, nodes.length]);
			expect(nodes.length).toBeGreaterThan(5);
			for (const place of places) expect(readVisioTransform(place)).not.toContain(NaN);
		}
	});
	it('leaves the bevel out where the pattern has gaps', () => {
		const layer = groupOf('round beveled').querySelector('[data-bevel-type]')!;
		const clip = svg.querySelector(layer.getAttribute('clip-path')!.slice(4, -1))!;
		const fills = [...groupOf('round beveled').querySelectorAll('[fill][clip-path]')];
		expect(clip.firstElementChild!.getAttribute('d')).toBe(
			fills.map((node) => node.getAttribute('d')).join(''),
		);
	});
	it('brightens a picture of a pattern as Visio does', () => {
		const fill = groupOf('bright').querySelector('[clip-path]')!.getAttribute('fill')!;
		const image = svg.querySelector(`${fill.slice(4, -1)} image`)!;
		expect(svg.querySelector(image.getAttribute('filter')!.slice(4, -1))!.localName).toBe('filter');
	});
});
