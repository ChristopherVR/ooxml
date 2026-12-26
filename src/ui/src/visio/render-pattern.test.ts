// @vitest-environment jsdom
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { assertViewableDocument, copySnapshotScene } from 'ooxml-core/visio/ui';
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
	return { svg, group, warnings, dispose, shape, paths: [...group.querySelectorAll('path')] };
}
const paint = (path: Element) => [path.getAttribute('fill'), path.getAttribute('stroke')];

describe('custom patterns', () => {
	it('clips the repeats of a fill to the shape and keeps its outline for the pointer', () => {
		const { svg, paths, shape, dispose } = draw('tiles oval', { interactive: true });
		const [outline] = shape.geometry;
		const base = paths.find((path) => path.getAttribute('d') === outline!.path)!;
		expect(paint(base)).toEqual(['none', 'none']);
		expect(base.getAttribute('pointer-events')).toBe('all');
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
		expect(paths[0]!.getAttribute('pointer-events')).toBe('stroke');
		expect(paths.slice(1).map((path) => paint(path)[0])).toEqual(['#ffc800', '#008000', '#ff0000']);
		expect([...warnings].join(' ')).not.toMatch(/pattern|Arrowhead/);
		dispose();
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
