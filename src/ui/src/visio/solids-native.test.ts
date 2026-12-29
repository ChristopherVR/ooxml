import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { inflateSync } from 'node:zlib';
import { parseVsdx } from 'ooxml-core/visio';
import { invertVisioTransform, readVisioTransform } from 'ooxml-core/visio/ui';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/solids-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { covers } from './svg-coverage.fixtures';
import { paintedAt, placedIn } from './svg-paint.fixtures';
import { exportDocumentPdfDetailed } from './viewer-pdf';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/solids-native.vsdx');
describe('3-D shapes, against the picture Visio 16 exports of them', async () => {
	const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	await prepareVisioCharts(drawing);
	const page = drawing.pages[0]!;
	const { svg, dispose } = renderPage(drawing, page);
	dispose();
	const root = svg.querySelector(':scope > g[transform]')!;
	const shapeOf = (name: string) =>
		root.querySelector(
			`[data-shape-id="${page.shapes.find((shape) => shape.name === name)!.id}"]`,
		)!;

	it.each(Object.entries(native.colors).filter(([name]) => name !== 'picture'))(
		'paints %s in the same light',
		(name, places) => {
			const group = shapeOf(name);
			const off = places.map(([x, y, ...color]) => {
				const own = paintedAt(root, group, x!, y!);
				return Math.max(...own.map((value, channel) => Math.abs(value - color[channel]!)));
			});
			// Levels of 255. A shape in the default light without its bevel is 30 to 60 off.
			expect(off.reduce((sum, value) => sum + value, 0) / off.length).toBeLessThan(7);
			expect(Math.max(...off)).toBeLessThan(40);
		},
	);

	it('shows a picture with the convergence of its perspective', () => {
		const group = shapeOf('picture');
		const cells = [...group.querySelectorAll('[data-converging] > g')];
		expect(cells.length).toBeGreaterThan(20);
		let dark = 0;
		for (const [x, y, red] of native.colors.picture) {
			const inside = cells.flatMap((cell) => {
				const [a, b, c, d, e, f] = invertVisioTransform(placedIn(root, cell))!;
				const at = [a * x! + c * y! + e, b * x! + d * y! + f] as const;
				const clip = svg.querySelector(cell.getAttribute('clip-path')!.slice(4, -1))!;
				return covers(clip.querySelector('path')!, ...at) ? [at] : [];
			});
			// The picture is a board of four by four squares, light at its upper left, 2.6 by 2.4 in large.
			const [at] = inside;
			const shown =
				at && (Math.floor((at[0] / 2.6) * 4) + Math.floor((1 - at[1] / 2.4) * 4)) % 2 === 1;
			expect(!!shown, `${x}, ${y}`).toBe(red! < 100);
			if (shown) dark++;
		}
		expect(dark).toBeGreaterThan(5);
		// What the pointer and a screen reader find is there once more, unseen.
		const flat = group.querySelector('[data-solid-flat]')!;
		expect(flat.getAttribute('opacity')).toBe('0');
		expect(readVisioTransform(flat.getAttribute('transform'))).not.toContain(NaN);
	});

	it('writes a converging text into a PDF as letters', async () => {
		const deep = structuredClone(page.shapes.find(({ name }) => name === 'perspective')!);
		// The picture of its bevel takes a browser.
		delete deep.style.bevel;
		Object.assign(deep.text, { plainText: 'Converging', runs: [] });
		const { blob, pages } = await exportDocumentPdfDetailed(document, {
			...drawing,
			pages: [{ ...page, shapes: [deep] }],
		});
		expect(pages).toEqual([expect.objectContaining({ mode: 'vector', degraded: [] })]);
		const drawn = Buffer.from(await blob.arrayBuffer())
			.toString('latin1')
			.split(/stream\r?\n/)
			.map((part) => {
				try {
					return inflateSync(Buffer.from(part, 'latin1')).toString('latin1');
				} catch {
					return '';
				}
			})
			.join('\n');
		const letters = (text: string) => text.match(/\(Converging\) Tj/g)?.length;
		expect(letters(drawn)).toBeGreaterThan(20);
		// A reader finds and copies them once: the triangles stand for no text of their own.
		expect(letters(drawn.replace(/\/Span <<\/ActualText \(\)>> BDC[^]*?EMC/g, ''))).toBe(1);
	});
});
