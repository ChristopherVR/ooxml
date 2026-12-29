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
