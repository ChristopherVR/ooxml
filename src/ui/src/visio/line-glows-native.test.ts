import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/line-glows-native.json';
import { prepareVisioCharts } from './chart-painter';
import { glowCoverage } from './glow-coverage.fixtures';
import { BLURRED_DASHES, withCopies } from './pdf-copies';
import { renderPage } from './render-svg';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/line-glows-native.vsdx');
const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
await prepareVisioCharts(drawing);
const page = drawing.pages[0]!;
const drawn = renderPage(drawing, page);
drawn.dispose();
// As the PDF writer gets it.
const svg = withCopies(drawn.svg);

/** The opacity of the glow of a shape at a place on the page, as the PDF writer paints it. */
function glowOf(name: string): (x: number, y: number) => number {
	const shape = page.shapes.find((item) => item.name === name)!;
	const opacity = glowCoverage(
		svg.querySelector(`[data-shape-id="${shape.id}"] [data-glow]`)!,
		svg,
	);
	return (x, up) => opacity(x, page.height - up);
}
/** How far the glow is from what Visio shows, on average over the places where either shows one. */
function difference(name: keyof typeof native.shapes): number {
	const { at, grid } = native.shapes[name];
	const opacity = glowOf(name);
	const differences = grid.flatMap((line, down) =>
		[...line].flatMap((digit, across) => {
			const x = at[0]! + native.step * across,
				y = at[1]! - native.step * down;
			const own = opacity(x, y),
				seen = (Number(digit) + 0.5) / 10;
			return own < 0.1 && digit === '0' ? [] : [Math.max(0, Math.abs(own - seen) - 0.05)];
		}),
	);
	return differences.reduce((sum, value) => sum + value, 0) / differences.length;
}
const names = (Object.keys(native.shapes) as (keyof typeof native.shapes)[]).filter(
	// Between extended caps Visio starts the dashes themselves elsewhere.
	(name) => !/^(?:soft|.*(?:extended [234]))/.test(name),
);

describe('the glow of lines and of shapes in 3-D', () => {
	it.each(names)('lies where Visio 16 paints it: %s', (name) => {
		expect(difference(name)).toBeLessThan(0.045);
	});
	it('gives the writer the dashes of a soft-edged line apart from its arrowhead', () => {
		const { id } = page.shapes.find((shape) => shape.name === 'soft flat')!;
		const paths = (root: Element) => [...root.querySelectorAll(`[data-shape-id="${id}"] path`)];
		const [whole] = paths(drawn.svg).filter((path) => path.hasAttribute('stroke-dasharray'));
		expect(whole!.hasAttribute('marker-end')).toBe(true);
		const [head, line] = paths(svg);
		expect(head!.getAttribute('stroke')).toBe('none');
		expect(head!.getAttribute('marker-end')).toBe(whole!.getAttribute('marker-end'));
		expect(line!.hasAttribute('marker-end')).toBe(false);
		expect(line!.getAttribute('stroke')).toBe(whole!.getAttribute('stroke'));
		// Two dashes, the gap between them where Visio has it.
		expect(line!.getAttribute('d')!.match(/M/g)).toHaveLength(2);
		// Blurred together, by the filter the whole line had.
		expect(head!.parentElement).toBe(line!.parentElement);
		expect(head!.parentElement!.getAttribute('filter')).toBe(whole!.getAttribute('filter'));
		expect(svg.querySelector(BLURRED_DASHES)).toBeNull();
	});
});
