import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import native from '../../../core/visio/__fixtures__/bullet-positions-native.json';
import { layoutParagraphs } from './paragraph-layout';
import { renderPage } from './render-svg';
import type { MeasureText } from './text-layout';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/bullet-positions-native.vsdx');
const advances: Record<string, number> = native.arialAdvances;
const measure: MeasureText = (text, run) =>
	Array.from(text).reduce((sum, char) => sum + (advances[char] ?? 0), 0) * run.fontSize;
const load = () => parseVsdx(new Uint8Array(readFileSync(fixture)));

it('places bullets and the text after them where Visio does', async () => {
	const page = (await load()).pages[0]!;
	for (const [name, visio] of Object.entries(native.positions)) {
		const text = page.shapes.find((shape) => shape.nameU === name)!.text!;
		const { lines } = layoutParagraphs(text, measure);
		expect(
			lines.map((line) =>
				line.runs
					.map((run) => run.text)
					.join('')
					.trim(),
			),
			name,
		).toEqual(visio.map(({ line }) => line));
		for (const [index, line] of lines.entries()) {
			const expected: { text: number; bullet?: number } = visio[index]!;
			const start = line.align === 'center' ? line.x - line.width / 2 : line.x;
			// Measured in a picture, to about a quarter of a point.
			expect(Math.abs(start * 72 - expected.text), `${name}: ${expected.text}`).toBeLessThan(0.3);
			expect(!!line.bullet, name).toBe(expected.bullet !== undefined);
			if (line.bullet)
				expect(
					Math.abs((start - line.bullet.gap) * 72 - expected.bullet!),
					`${name}: bullet ${expected.bullet}`,
				).toBeLessThan(0.3);
		}
	}
});

it('draws a bullet of the user like the first letter, and makes room for its size', async () => {
	const model = await load();
	const page = model.pages[0]!;
	const shape = page.shapes.find((item) => item.nameU === 'first letter')!;
	const { lines } = layoutParagraphs(shape.text!, measure);
	expect(lines.map((line) => line.height)).toEqual([
		expect.closeTo(0.3),
		expect.closeTo(0.2),
		expect.closeTo(0.3),
	]);
	const { svg, dispose } = renderPage(model, page);
	const bullets = [...svg.querySelectorAll('text')].filter((node) => node.textContent === '+');
	expect(
		bullets.map((node) =>
			['x', 'fill', 'font-weight', 'font-size'].map((name) => node.getAttribute(name)),
		),
	).toEqual([
		['0', '#c0392b', 'bold', '0.25'],
		['0', '#000000', null, '0.25'],
	]);
	dispose();
});
