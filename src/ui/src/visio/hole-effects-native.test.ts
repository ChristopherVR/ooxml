import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import native from '../../../core/visio/__fixtures__/hole-effects-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { covers, coversIn } from './svg-coverage.fixtures';
import { paintedAt } from './svg-paint.fixtures';
import { exportDocumentPdf } from './viewer-pdf';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/hole-effects-native.vsdx');
const EFFECTS = ['shadow', 'glow', 'contour', 'extrusion'].map((name) => `[data-${name}] path`);

describe('effects around a hole, as Visio 16 paints them', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	await prepareVisioCharts(model);
	const page = model.pages[0]!;
	const draw = (name: string, run: (group: Element, svg: Element) => void) => {
		const shape = page.shapes.find((item) => item.nameU === name)!;
		const { svg, dispose } = renderPage(model, page, { interactive: true });
		run(svg.querySelector(`[data-shape-id="${shape.id}"]`)!, svg);
		dispose();
	};
	it.each(Object.entries(native))('%s', (name, points) => {
		draw(name, (group, svg) => {
			const painted = [...group.querySelectorAll(EFFECTS.join())];
			const tiles = [...group.querySelectorAll('[clip-path]')];
			// A bevel is a picture over the shape.
			const relief = group.querySelector('[data-bevel] image');
			expect(painted.length + tiles.length + Number(!!relief)).toBeGreaterThan(0);
			for (const [x, y, expected] of points as [number, number, boolean][]) {
				const shown =
					(relief && paintedAt(group, group, x, y).some((value) => value < 250)) ||
					painted.some((path) => coversIn(group, path, x, y)) ||
					tiles.some((tile) => {
						const clip = svg.querySelector(tile.getAttribute('clip-path')!.slice(4, -1))!;
						return covers(clip.querySelector('path')!, x, y, 'clip-rule');
					});
				expect(shown, `${x}, ${y}`).toBe(expected);
			}
		});
	});
	it('fills with a custom pattern once, and a click in the hole misses', () => {
		draw('pattern', (group) => {
			const area = group.querySelector('[data-geometry="area"]')!;
			expect(area.getAttribute('fill')).toBe('none');
			expect(area.getAttribute('fill-rule')).toBe('evenodd');
			expect(area.getAttribute('style')).toContain('var(--visio-hit, all)');
			const lines = [...group.querySelectorAll('[data-geometry=""]')];
			expect(lines).toHaveLength(2);
			for (const line of lines) expect(line.getAttribute('style') ?? '').not.toContain('all');
			expect(
				new Set(
					[...group.querySelectorAll('[clip-path]')].map((tile) => tile.getAttribute('clip-path')),
				).size,
			).toBe(1);
		});
	});
	it('leaves the hole open in the shadow in a PDF', async () => {
		const shapes = page.shapes.filter(({ nameU }) => nameU === 'shadow');
		const pdf = await exportDocumentPdf(document, { ...model, pages: [{ ...page, shapes }] });
		const drawn = Buffer.from(await pdf.arrayBuffer())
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
		// The shadow and the shape, each with the even-odd operator.
		expect(drawn.match(/(^|\s)f\*(?=\s|$)/g)).toHaveLength(2);
		expect(drawn).not.toMatch(/(^|\s)f(?=\s|$)/);
	});
	it('gives an open outline with a fill depth on its closing side', () => {
		draw('solid open corner', (group) =>
			expect(group.querySelectorAll('[data-extrusion] path').length).toBeGreaterThan(0),
		);
	});
});

it('marks no selection, focus or connector target on the edges of a filled area', () => {
	for (const file of ['canvas.css', 'ribbon.css']) {
		const css = readFileSync(resolve(process.cwd(), 'src/visio/styles', file), 'utf8');
		const rules = css
			.replace(/\/\*[^]*?\*\//g, '')
			.split('}')
			.map((rule) => rule.split('{')[0]!)
			.filter((selector) => /\[data-geometry\]/.test(selector));
		expect(rules.length).toBeGreaterThan(0);
		for (const selector of rules) expect(selector).toContain("[data-geometry='area']");
	}
});
