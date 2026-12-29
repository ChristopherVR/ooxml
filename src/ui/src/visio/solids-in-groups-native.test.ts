import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { invertVisioTransform } from 'ooxml-core/visio/ui';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/solids-in-groups-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { covers } from './svg-coverage.fixtures';
import { paintedAt, placedIn } from './svg-paint.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/solids-in-groups-native.vsdx');
describe('solids in 3-D groups, against the picture Visio 16 exports of them', async () => {
	const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const { svg, dispose } = renderPage(drawing, page);
	dispose();
	const root = svg.querySelector(':scope > g[transform]')!;
	/** Whether the glow of a group is at a place of the page in full. */
	const glows = (group: Element, x: number, y: number) =>
		[...group.querySelectorAll('[data-glow] path')].some((path) => {
			const [a, b, c, d, e, f] = invertVisioTransform(placedIn(root, path))!;
			return covers(path, a * x + c * y + e, b * x + d * y + f);
		});

	// Visio 16 exports of the same orange panels with 50% fill transparency or a clear material.
	it.each([
		['angle in angle', 0, 5.7, 5.559, [162, 119, 103]],
		['inner first', 0, 9.733, 5.991, [163, 194, 238]],
		['inner depth', 0, 5.433, 4.534, [124, 132, 76]],
		['on a card', 0, 10.4, 4.391, [119, 79, 49]],
		['angle in angle', 10, 5.7, 5.559, [163, 132, 118]],
		['inner depth', 11, 5.433, 4.534, [92, 128, 70]],
	] as const)('shows an insert through %s with material %i', (name, material, x, y, rgb) => {
		const group = page.shapes.find((shape) => shape.name === name)!;
		const children = group.children.map((shape) => {
			if (!shape.name.endsWith(' outer')) return shape;
			const { style } = shape;
			const change = material ? { bevel: { ...style.bevel!, material } } : { fillOpacity: 0.5 };
			return { ...shape, style: { ...style, ...change } };
		});
		const source = { ...page, shapes: [{ ...group, children }] };
		const result = renderPage({ ...drawing, pages: [source] }, source);
		const layer = result.svg.querySelector(':scope > g[transform]')!;
		const panel = layer.querySelector(`[data-shape-id="${group.id}"]`)!;
		const color = paintedAt(layer, panel, x, y);
		result.dispose();
		expect(panel.querySelectorAll('[data-shape-id]')).toHaveLength(2);
		expect(Math.max(...color.map((c, i) => Math.abs(c - rgb[i]!)))).toBeLessThan(16);
	});

	it('clips the bevel only while the layer holding the card is visible', () => {
		const group = page.shapes.find((shape) => shape.name === 'on a card')!;
		const [card, panel] = group.children;
		const bevel = (visible: boolean, override?: boolean) => {
			const layer = { id: '0', name: 'Card', visible, printable: true, locked: false };
			const outer = {
				...card!,
				layerIds: [layer.id],
				hidden: !visible,
				visibility: {
					guide: false,
					noShow: false,
					layerHidden: !visible,
					layerPrintSummary: 'all-enabled' as const,
				},
			};
			const source = {
				...page,
				layers: [layer],
				shapes: [{ ...group, children: [outer, panel!] }],
			};
			const layerVisibilityOverrides =
				override === undefined ? [] : [{ pageId: page.id, layerId: layer.id, visible: override }];
			const result = renderPage({ ...drawing, pages: [source] }, source, {
				layerVisibilityOverrides,
			});
			const shown = (id: string) => result.svg.querySelector(`[data-shape-id="${id}"]`);
			expect(!!shown(card!.id)).toBe(override ?? visible);
			const pixels = shown(panel!.id)!.querySelector('[data-bevel] image')!.getAttribute('href');
			result.dispose();
			return pixels;
		};
		const covered = bevel(true);
		const uncovered = bevel(false);
		expect(covered === uncovered).toBe(false);
		expect(bevel(true, false) === uncovered).toBe(true);
		expect(bevel(false, true) === covered).toBe(true);
	});

	it.each(Object.entries(native))('paints what Visio shows of %s', (name, places) => {
		const { id } = page.shapes.find((shape) => shape.name === name)!;
		const group = root.querySelector(`[data-shape-id="${id}"]`)!;
		for (const [x, y, ...color] of places) {
			const own = paintedAt(root, group, x!, y!);
			const blank = own.every((value) => value > 250);
			const [red, green] = color as [number, number, number];
			// A glow is not among the colors, and it fades.
			if (green - red > 20 && green > 150 && red < 230 && blank)
				expect(glows(group, x!, y!), `${x}, ${y}`).toBe(true);
			else {
				const off = Math.max(...own.map((value, channel) => Math.abs(value - color[channel]!)));
				expect(off, `${x}, ${y}`).toBeLessThan(16);
				if (Math.min(...color) > 250) expect(glows(group, x!, y!), `${x}, ${y}`).toBe(false);
			}
		}
	});
});
