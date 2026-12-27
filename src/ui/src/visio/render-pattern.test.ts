// @vitest-environment jsdom
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { assertViewableDocument, copySnapshotScene } from 'ooxml-core/visio/ui';
import { box, draw as readPatterns, use } from '../../../core/visio/pattern-test-fixtures';
import { cell, rectangle, shape } from '../../../core/visio/test-fixtures';
import { exportPageSvg } from './export-svg';
import { createPrintSnapshot } from './print-snapshot';
import { renderPage } from './render-svg';

let native: VisioDocument;
beforeAll(async () => {
	const file = '../core/visio/__fixtures__/custom-patterns-native.vsdx';
	native = await parseVsdx(new Uint8Array(await readFile(resolve(process.cwd(), file))));
});

/** A drawing of one shape of the native fixture. */
function only(name: string, change: (shape: VisioShape) => void = () => undefined) {
	const page = native.pages.find(({ shapes }) => shapes.some(({ nameU }) => nameU === name))!;
	const shape = structuredClone(page.shapes.find(({ nameU }) => nameU === name)!);
	change(shape);
	const model: VisioDocument = { ...native, pages: [{ ...page, shapes: [shape] }] };
	return { model, shape };
}
function draw(name: string, options: object = {}, change?: (shape: VisioShape) => void) {
	const { model, shape } = only(name, change);
	const { svg, warnings, dispose } = renderPage(model, model.pages[0]!, options);
	const group = svg.querySelector(`[data-shape-id="${shape.id}"]`)!;
	const paths = [...group.querySelectorAll('path:not([data-geometry="mark"])')];
	return { svg, group, warnings, dispose, shape, paths };
}
const paint = (path: Element) => [path.getAttribute('fill'), path.getAttribute('stroke')];

describe('custom patterns', () => {
	it('clips the repeats of a fill to the shape and keeps its outline for the pointer', () => {
		const { svg, paths, shape, dispose } = draw('tiles oval', { interactive: true });
		const [outline] = shape.geometry;
		const base = paths.find((path) => path.getAttribute('d') === outline!.path)!;
		expect(paint(base)).toEqual(['none', 'none']);
		expect(base.getAttribute('style')).toContain('var(--visio-hit, all)');
		const tiles = paths.filter((path) => path.hasAttribute('clip-path'));
		expect(tiles.map((path) => paint(path)[0])).toEqual(['#ffc800', '#006400', '#b4dcff']);
		for (const tile of tiles) {
			const clip = svg.querySelector(tile.getAttribute('clip-path')!.slice(4, -1))!;
			expect(clip.querySelector('path')!.getAttribute('d')).toBe(outline!.path);
		}
		dispose();
	});
	it('draws a line pattern instead of the line, which still takes the pointer', () => {
		const { paths, warnings, dispose } = draw('bent bends', { interactive: true });
		expect(paint(paths[0]!)).toEqual(['none', 'none']);
		expect(paths[0]!.getAttribute('style')).toContain('var(--visio-hit, stroke)');
		expect(paths.slice(1).map((path) => paint(path)[0])).toEqual(['#ffc800', '#008000', '#ff0000']);
		expect([...warnings].join(' ')).not.toMatch(/pattern|Arrowhead/);
		dispose();
	});
	it('keeps a mark on top for the selection, on screen only and not for the pointer', () => {
		for (const name of ['bent bends', 'annotated straight', 'end size 2']) {
			const { group, dispose } = draw(name, { interactive: true });
			const base = group.querySelector('[data-geometry=""]')!;
			const mark = [...group.querySelectorAll('path')].at(-1)!;
			expect(mark.matches('[data-shape-id] > [data-geometry="mark"]')).toBe(true);
			expect(mark.getAttribute('d')).toBe(base.getAttribute('d'));
			// The canvas styles give it a stroke; without them it shows nothing.
			expect([paint(mark), mark.getAttribute('pointer-events')]).toEqual([['none', null], 'none']);
			dispose();
			const { model } = only(name);
			expect(exportPageSvg(model).svg).not.toContain('data-geometry');
		}
		// The line around a fill pattern lies on top by itself.
		const tiles = draw('tiles oval', { interactive: true });
		const last = tiles.group.querySelector('path:last-of-type')!;
		expect(last.matches('[data-geometry=""]:not([clip-path])')).toBe(true);
		tiles.dispose();
		const plain = draw('line gone', { interactive: true });
		expect(plain.group.querySelectorAll('[data-geometry]')).toHaveLength(1);
		plain.dispose();
	});
	it('draws the line below an annotated pattern and below a line end', () => {
		for (const name of ['annotated straight', 'end size 2']) {
			const { paths, warnings, dispose } = draw(name);
			expect(paint(paths[0]!)).toEqual(['none', '#008000']);
			expect(paths.length).toBeGreaterThan(3);
			expect([...warnings].join(' ')).not.toMatch(/pattern|Arrowhead/);
			dispose();
		}
	});
	it('says so when a master is missing', () => {
		const { warnings, dispose } = draw('line gone');
		expect([...warnings]).toContain('An unresolved line pattern is shown as a solid stroke.');
		dispose();
	});
	it('casts the shadow of a custom line as strong as the line, not the fill', () => {
		const shadow = { color: '#808080', opacity: 1, offsetX: 0.1, offsetY: -0.1, blur: 0 };
		const { group, dispose } = draw('bent bends', {}, (shape) =>
			Object.assign(shape.style, { shadow, fillOpacity: 0, lineOpacity: 0.5 }),
		);
		const cast = [...group.querySelectorAll('[data-shadow] path')];
		expect(cast.length).toBeGreaterThan(0);
		for (const path of cast) {
			expect(paint(path)[0]).toBe('#808080');
			expect(path.getAttribute('opacity')).toBe('0.5');
		}
		dispose();
	});
	it('follows a line end with the glow, and leaves a fill pattern out of the shadow', () => {
		const glow = { color: '#ff00ff', opacity: 1, size: 0.1 };
		const end = draw('end size 5', {}, (shape) => Object.assign(shape.style, { glow }));
		const halo = end.group.querySelector('[data-glow]')!;
		expect(halo.querySelectorAll('path').length).toBeGreaterThan(3);
		end.dispose();
		const shadow = { color: '#808080', opacity: 1, offsetX: 0.1, offsetY: -0.1, blur: 0 };
		const fill = draw('tiles', {}, (shape) => Object.assign(shape.style, { shadow }));
		const cast = [...fill.group.querySelectorAll('[data-shadow] path')];
		expect(cast.some((path) => path.getAttribute('fill') !== 'none')).toBe(false);
		fill.dispose();
	});
	it('exports and prints the same outlines', () => {
		for (const name of ['tiles', 'zigzag arc', 'tube straight', 'end upright sloped']) {
			const { model, shape } = only(name);
			const { pattern } = shape.geometry[0]!;
			const outlines = [pattern!.fill, pattern!.line, pattern!.over]
				.flatMap((paints) => paints ?? [])
				.map(({ path }) => path);
			expect(outlines.length).toBeGreaterThan(0);
			const printed = createPrintSnapshot(model, { pageIndices: [0] }).pages[0]!.svg;
			for (const svg of [exportPageSvg(model).svg, printed])
				for (const d of outlines) expect(svg).toContain(`d="${d}"`);
		}
	});
});

describe('a scene with custom patterns', () => {
	it('is exported and printed however many gradients its patterns repeat', async () => {
		const tube =
			cell('LinePattern', 0) +
			cell('FillPattern', 31) +
			cell('FillForegnd', '#ff0000') +
			cell('FillBkgnd', '#00ff00');
		const squares = Array.from({ length: 400 }, (_, index) =>
			shape(String(index + 1), box(3) + cell('FillPattern', 254, use('tube')) + rectangle),
		);
		const { model } = await readPatterns(squares.join(''), [
			{ name: 'tube', flags: 4, shapes: shape('5', box(1) + tube + rectangle) },
		]);
		expect(model.pages[0]!.shapes[0]!.geometry[0]!.pattern).toBeUndefined();
		expect(model.pages[0]!.shapes.at(-1)!.geometry[0]!.pattern!.fill!.length).toBeGreaterThan(0);
		expect(exportPageSvg(model).byteLength).toBeGreaterThan(100_000);
		expect(() => createPrintSnapshot(model, { pageIndices: [0] })).not.toThrow();
	});
	it('prints an arrow on a line whose last row is never cut as the export does', () => {
		const { model, shape: line } = only('line gone', ({ geometry: [geometry], style }) => {
			geometry!.ends = ['line', 'polyline'];
			Object.assign(style, { linePattern: 1, startArrow: 0, endArrow: 13 });
		});
		const copy = copySnapshotScene(model).pages[0]!.shapes[0]!;
		expect(copy.geometry).toEqual(line.geometry);
		const outline = (svg: string) => svg.match(/<path[^>]* d="[^"]*"/g);
		const printed = createPrintSnapshot(model, { pageIndices: [0] }).pages[0]!.svg;
		expect(outline(printed)).toEqual(outline(exportPageSvg(model).svg));
	});
	it('is copied whole', () => {
		const { model, shape } = only('tube straight');
		const copy = copySnapshotScene(model).pages[0]!.shapes[0]!;
		expect(copy.geometry).toEqual(shape.geometry);
		expect(copy.geometry[0]!.pattern).not.toBe(shape.geometry[0]!.pattern);
	});
	it('is checked like every other outline', () => {
		expect(() => assertViewableDocument(native)).not.toThrow();
		const { path, style } = only('bent straight').shape.geometry[0]!.pattern!.line![0]!;
		const refused = [
			{ path: 'M 0 0 '.repeat(3_000_000), style },
			{ path, style: { ...style, lineWidth: NaN } },
		];
		for (const paint of refused) {
			const { model } = only('bent straight', (shape) => {
				shape.geometry[0]!.pattern!.line = [paint];
			});
			expect(() => assertViewableDocument(model)).toThrow();
		}
	});
});
