import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { visioPathBox } from 'ooxml-core/visio/ui';
import { expect, it } from 'vitest';
import { decodePng } from '../../../core/drawingml/raster-decode';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { placedIn } from './svg-paint.fixtures';

const file = (extension: string) =>
	new Uint8Array(
		readFileSync(
			resolve(process.cwd(), '../core/visio/__fixtures__/scene-centre-native.' + extension),
		),
	);

// Find the four edges of one colour in a tile of the Visio export, leaving out antialiasing.
const native = decodePng(file('png'))!;
const dpi = 144;
function tileBox(index: number, match: (r: number, g: number, b: number) => boolean) {
	const { rgb, width, height } = native;
	const x0 = (index % 3) * (width / 3);
	const y0 = Math.floor(index / 3) * (height / 5);
	let left = width,
		top = height,
		right = 0,
		bottom = 0;
	for (let y = y0; y < y0 + height / 5; y++)
		for (let x = x0; x < x0 + width / 3; x++) {
			const at = (y * width + x) * 3;
			if (!match(rgb[at]!, rgb[at + 1]!, rgb[at + 2]!)) continue;
			left = Math.min(left, x);
			top = Math.min(top, y);
			right = Math.max(right, x + 1);
			bottom = Math.max(bottom, y + 1);
		}
	expect(right).toBeGreaterThan(left);
	return [left, top, right, bottom] as const;
}

it('places both panels about the centre of what Visio turns, even in a nested group', async () => {
	const drawing = await parseVsdx(file('vsdx'));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const groups = page.shapes.filter((shape) => shape.kind === 'group');
	expect(groups).toHaveLength(15);
	const { svg, dispose } = renderPage(drawing, page);
	try {
		for (const [index, group] of groups.entries()) {
			for (const [colour, box] of [
				['Red', tileBox(index, (r, g, b) => r === 220 && g === 65 && b === 30)],
				['Green', tileBox(index, (r, g, b) => r === 15 && g === 130 && b === 105)],
			] as const) {
				const name = colour + ' ' + group.nameU;
				const path = svg.querySelector(`[data-shape-name="${name}"] [data-geometry]`)!;
				const own = visioPathBox(path.getAttribute('d')!, placedIn(svg, path))!;
				const error = Math.max(...own.map((edge, i) => Math.abs(edge * dpi - box[i]!)));
				expect.soft(error, name).toBeLessThan(3);
			}
		}
		// The parallel group's own label uses a matrix, while its members use projected paths.
		const label = svg.querySelector('[data-shape-name="Group label"] tspan[x]')!;
		const [a, , c, , e] = placedIn(svg, label);
		const x = a * Number(label.getAttribute('x')) + c * Number(label.getAttribute('y')) + e;
		const [left, , right] = tileBox(10, (r, g, b) => Math.max(r, g, b) < 100);
		expect(Math.abs(x * dpi - (left + right) / 2)).toBeLessThan(3);
	} finally {
		dispose();
	}
});

it('keeps the camera still when a hidden layer is shown', async () => {
	const drawing = await parseVsdx(file('vsdx'));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const panelOn = (visible: boolean) => {
		const { svg, dispose } = renderPage(drawing, page, {
			layerVisibilityOverrides: [{ pageId: page.id, layerId: page.layers![0]!.id, visible }],
		});
		try {
			const member = (colour: string) =>
				svg.querySelector(`[data-shape-name="${colour} Layer"] [data-geometry]`);
			expect(!!member('Blue')).toBe(visible);
			return member('Red')!.getAttribute('d');
		} finally {
			dispose();
		}
	};
	expect(panelOn(true)).toBe(panelOn(false));
});
