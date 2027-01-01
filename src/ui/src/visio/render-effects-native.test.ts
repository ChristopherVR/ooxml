import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument } from 'ooxml-core/visio';
import { demoDocument, loadVisioSolids } from 'ooxml-core/visio/ui';
import { renderPage } from './render-svg';
import evidence from '../../../core/visio/__fixtures__/glow-soft-edges-native.json';

let model: VisioDocument;
beforeAll(async () => {
	const file = '../core/visio/__fixtures__/glow-soft-edges-native.vsdx';
	model = await parseVsdx(new Uint8Array(await readFile(resolve(process.cwd(), file))));
	await loadVisioSolids();
});

const number = (node: Element | null, name: string) => Number(node?.getAttribute(name) ?? 0);
/** Share of a blurred straight edge at `distance` inside it (the normal distribution). */
function covered(distance: number, deviation: number): number {
	const steps = 2000,
		from = -6 * deviation;
	if (distance <= from) return 0;
	const step = (Math.min(distance, 6 * deviation) - from) / steps;
	let sum = 0;
	for (let i = 0; i < steps; i++)
		sum += Math.exp(-((from + (i + 0.5) * step) ** 2) / (2 * deviation ** 2)) * step;
	return sum / (deviation * Math.sqrt(2 * Math.PI));
}

// Visio widens by whole pixels: below 8 pt the rounding outweighs what is compared here.
const cases = evidence.cases.filter((row) => row.pixelsPerInch === 600 && row.size >= 8);

describe('glow and soft edges against the Visio 16 PNG export', () => {
	it.each(cases)('$name at $transparency% transparency fades as in Visio', (row) => {
		const page = model.pages.find((entry) => entry.name === row.page)!;
		const shape = page.shapes.find((entry) => entry.nameU === row.name)!;
		const { svg, dispose } = renderPage(model, page);
		const group = svg.querySelector(`[data-shape-id="${shape.id}"]`)!;
		const geometry = group.querySelector('[data-geometry]')!;
		const glow = group.querySelector('[data-glow]');
		const filter = svg.querySelector((glow ?? geometry).getAttribute('filter')!.slice(4, -1))!;
		const inUnits = glow ? 128 : 1;
		const deviation = number(filter.querySelector('feGaussianBlur'), 'stdDeviation') / inUnits;
		const stroked = geometry.getAttribute('stroke') !== 'none';
		const half = stroked ? number(geometry, 'stroke-width') / 2 : 0;
		const spread = glow
			? number(glow.querySelector('path'), 'stroke-width') / 2 - half
			: -number(filter.querySelector('feMorphology'), 'radius');
		for (const [index, share] of evidence.shares.entries()) {
			const at = (share * row.size) / 72;
			const opacity = glow
				? number(glow, 'opacity') * covered(spread - at, deviation)
				: covered(at + spread, deviation);
			expect(Math.abs(opacity - row.opacity[index]!)).toBeLessThan(0.1);
		}
		dispose();
	});
});

function scene(change: (style: VisioDocument['pages'][0]['shapes'][0]['style']) => void) {
	const document = structuredClone(demoDocument);
	const shape = document.pages[0]!.shapes[1]!;
	document.pages[0]!.shapes = [shape];
	shape.geometry = [{ path: 'M 0 0 L 2 0', fill: false, stroke: true }];
	Object.assign(shape.style, { startArrow: 0, endArrow: 0, lineWidth: 0.1, linePattern: 1 });
	change(shape.style);
	return { document, shape, render: () => renderPage(document, document.pages[0]!) };
}
const glow = { color: '#ff0000', opacity: 1, size: 0.2 };

/** The line segments of a path, each as x, y, x, y. */
const edges = (path: Element) =>
	[...path.getAttribute('d')!.matchAll(/M (\S+) (\S+) L (\S+) (\S+)/g)].map((match) =>
		match.slice(1).map((value) => Math.round(Number(value) * 1e9) / 1e9 + 0),
	);

describe('glow outlines', () => {
	it('follow the arrowheads, in the glow colour', () => {
		const { render } = scene((style) => Object.assign(style, { glow, endArrow: 4 }));
		const { svg, dispose } = render();
		const [line, head] = [...svg.querySelectorAll('[data-glow] path')];
		expect(line!.getAttribute('stroke-linecap')).toBe('round');
		expect(head!.getAttribute('fill')).toBe('#ff0000');
		// The tip lies on the end of the line as drawn before it was cut back.
		const [, , , , x, y] = head!.getAttribute('transform')!.slice(7, -1).split(' ').map(Number);
		expect([x, y]).toEqual([expect.closeTo(2, 9), expect.closeTo(0, 9)]);
		dispose();
	});
	it.each([
		['butt', 2],
		['square', 2.05],
	] as const)('end %s caps square, with round corners', (lineCap, x) => {
		const { render } = scene((style) => Object.assign(style, { glow, lineCap }));
		const { svg, dispose } = render();
		const paths = [...svg.querySelectorAll('[data-glow] path')];
		expect(paths[0]!.getAttribute('stroke-linecap')).toBe('butt');
		const edge = paths.at(-1)!;
		expect(edge.getAttribute('stroke-linecap')).toBe('round');
		expect(edges(edge)).toEqual([
			[lineCap === 'square' ? -0.05 : 0, 0.05, lineCap === 'square' ? -0.05 : 0, -0.05],
			[x, -0.05, x, 0.05],
		]);
		dispose();
	});
	it('go round the ends at every gap in a line', () => {
		const { shape, render } = scene((style) => Object.assign(style, { glow, lineCap: 'square' }));
		shape.geometry = [
			{ path: 'M 0 0 L 0.5 0 M 1 0 L 1.5 0 M 0 1 L 0 2', fill: false, stroke: true },
		];
		const { svg, dispose } = render();
		const [, squares, ends] = [...svg.querySelectorAll('[data-glow] path')];
		expect(edges(squares!)).toHaveLength(6);
		expect(
			edges(ends!).map(([left, bottom, right, top]) => [
				(left! + right!) / 2,
				(bottom! + top!) / 2,
			]),
		).toEqual(
			[
				[-0.05, 0],
				[0.55, 0],
				[0.95, 0],
				[1.55, 0],
				[0, 0.95],
				[0, 2.05],
			].map(([x, y]) => [expect.closeTo(x!, 9), expect.closeTo(y!, 9)]),
		);
		dispose();
	});
	it('leave out a fill or line that is fully transparent', () => {
		const { shape, render } = scene((style) =>
			Object.assign(style, { glow, fill: '#00ff00', fillOpacity: 0 }),
		);
		shape.geometry = [{ path: 'M 0 0 L 2 0 L 2 1 Z', fill: true, stroke: true }];
		const open = render();
		expect(open.svg.querySelector('[data-glow] path')!.getAttribute('fill')).toBe('none');
		open.dispose();
		shape.style.lineOpacity = 0;
		const clear = render();
		expect(clear.svg.querySelector('[data-glow]')).toBeNull();
		clear.dispose();
	});
	it('reach around geometry outside the shape box', () => {
		const { shape, render } = scene((style) => Object.assign(style, { glow }));
		shape.geometry = [{ path: 'M 0 0 C 0 3 2 3 2 0', fill: false, stroke: true }];
		const { svg, dispose } = render();
		const filter = svg.querySelector('filter')!;
		// The curve turns at 2.25, below its control points.
		expect(number(filter, 'y') + number(filter, 'height')).toBeGreaterThan(2.25 + glow.size);
		dispose();
	});
});

describe('soft edges', () => {
	it('mask all outlines of a shape together, by their opaque silhouette', () => {
		const { shape, render } = scene((style) =>
			Object.assign(style, { softEdges: 0.1, fill: '#00ff00', fillOpacity: 0.4 }),
		);
		shape.geometry = [
			{ path: 'M 0 0 L 2 0 L 2 1 L 0 0', fill: true, stroke: true },
			{ path: 'M 1 0 L 1 1', fill: false, stroke: true },
		];
		const { svg, dispose } = render();
		const paths = [...svg.querySelectorAll('[data-geometry]')];
		// The filled area lies under the lines of both sections.
		expect(paths).toHaveLength(3);
		expect(paths[0]!.parentElement).toBe(paths[1]!.parentElement);
		// The connector tool's highlight reaches the outlines through this wrapper.
		const soft = paths[0]!.closest('[data-shape-id] > [data-soft-edges]')!;
		expect(soft.getAttribute('filter')).toMatch(/^url\(#visio-soft-edges-/);
		expect(paths.some((path) => path.hasAttribute('filter'))).toBe(false);
		expect(number(svg.querySelector('feFuncA'), 'slope')).toBe(2.5);
		dispose();
	});
});
