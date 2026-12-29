import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { convertSvgPage } from 'ooxml-core/pdf/write';
import { parseVsdx, type VisioStyle } from 'ooxml-core/visio';
import { loadVisioSolids } from 'ooxml-core/visio/ui';
import { cssNumbers } from '../../../core/test-support/css-calc';
import { estimatePageSvgBytes, exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { glowCoverage } from './glow-coverage.fixtures';
import { renderPage, type RenderOptions } from './render-svg';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/line-outlines-native.vsdx');
let drawing: Awaited<ReturnType<typeof parseVsdx>>;
beforeAll(async () => {
	drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
	await loadVisioSolids();
});

/** The page with one case of the recording, whose look may differ from the recorded one. */
function one(page: string, name: string, change: Partial<VisioStyle> = {}) {
	const source = drawing.pages.find((entry) => entry.name === page)!;
	const shape = source.shapes.find((entry) => entry.nameU === name)!;
	const shapes = [{ ...shape, style: { ...shape.style, ...change } }];
	return { ...drawing, pages: [{ ...source, shapes }] };
}
function draw(options: RenderOptions, ...from: Parameters<typeof one>): Element {
	const document = one(...from);
	const { svg, dispose } = renderPage(document, document.pages[0]!, options);
	dispose();
	return svg.querySelector('[data-shape-id]') ?? svg;
}
const paths = (root: Element) => [...root.querySelectorAll('path')];
const value = (node: Element, name: string) => node.getAttribute(name);

describe('a compound line', () => {
	it('is an area in the paint of the line, over the outline that takes the pointer', () => {
		const lines = paths(
			draw({ interactive: true, zoomed: true }, 'compound', 'box type 1', { lineOpacity: 0.5 }),
		);
		const strands = lines.find(
			(path) => value(path, 'fill') === '#000000' && value(path, 'stroke') === 'none',
		)!;
		expect(value(strands, 'fill-opacity')).toBe('0.5');
		expect(value(strands, 'd')!.match(/M/g)).toHaveLength(4);
		const base = lines.find((path) => path.dataset.geometry === '')!;
		expect(value(base, 'stroke')).toBe('none');
		expect(base.style.pointerEvents).toContain('all');
	});
	it('is a plain line where it is under one and a half pixels wide', () => {
		const svg = draw({ zoomed: true }, 'compound', 'line type 1', { lineWidth: 0.02 });
		const thin = paths(svg).find(
			(path) =>
				path.style.strokeWidth.includes('--vv-hairline') && value(path, 'stroke') !== 'none',
		)!;
		const width = (hairline: number) =>
			cssNumbers(thin.style.strokeWidth, { '--vv-hairline': hairline })[0];
		expect([0.01, 0.0134, 0.02].map(width)).toEqual([0, 0.0134, 0.02]);
		const document = one('compound', 'line type 1', { lineWidth: 0.02 });
		const strands = (hairline: number) =>
			exportPageSvg(document, 0, { hairline }).svg.includes('fill-opacity="1" stroke="none"');
		expect([strands(0.01), strands(0.02)]).toEqual([true, false]);
	});
	it('says so when it is too detailed, and is drawn plain', () => {
		const source = one('compound', 'line type 1');
		const [page] = source.pages;
		const path = `M 0 0 ${Array.from({ length: 60_000 }, (_, i) => `L ${i / 1e5} ${i % 2}`).join(' ')}`;
		const [shape] = page!.shapes;
		const shapes = [{ ...shape!, geometry: [{ ...shape!.geometry[0]!, path }] }];
		const document = { ...source, pages: [{ ...page!, shapes }] };
		const { svg, warnings, dispose } = renderPage(document, document.pages[0]!);
		dispose();
		expect([...warnings].join()).toContain('too detailed');
		expect(paths(svg).some((line) => value(line, 'stroke') === '#000000')).toBe(true);
	});
});

describe('the corners of a line', () => {
	it.each(['box cap 1', 'box cap 2'])('are mitred up to twice its width: %s', (name) => {
		const [line] = paths(draw({}, 'corners', name));
		expect(value(line!, 'stroke-linejoin')).toBe('miter');
		expect(Number(value(line!, 'stroke-miterlimit'))).toBeCloseTo(2, 1);
		expect(value(line!, 'd')).toMatch(/Z$/);
	});
	it('are round with round ends, and not joined where one of several parts starts', () => {
		const [line] = paths(draw({}, 'corners', 'box cap 0'));
		expect(value(line!, 'stroke-linejoin')).toBe('round');
		expect(value(line!, 'stroke-miterlimit')).toBeNull();
		expect(value(paths(draw({}, 'corners', 'two boxes, flat'))[0]!, 'd')).not.toContain('Z');
	});
	it('keep the limit in the shadow and in the PDF', () => {
		const document = one('corners', 'box cap 1', {
			fillPatternIndex: 0,
			shadow: { color: '#ff0000', opacity: 1, offsetX: 0.1, offsetY: -0.1, blur: 0 },
		});
		const { svg, width, height } = exportPageSvg(document, 0);
		const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		const limits = root.querySelectorAll('[stroke-linejoin="miter"][stroke-miterlimit]');
		expect(limits.length).toBeGreaterThan(1);
		const page = convertSvgPage(root, width, height, new Map());
		expect(page.page!.content).toMatch(/2\.01 M\s/);
	});
});

describe('the size of compound lines in an export', () => {
	const many = (count: number, name: string, change: Partial<VisioStyle>, path?: string) => {
		const document = one('corners', name, change);
		const [page] = document.pages;
		const [shape] = page!.shapes;
		const geometry = path ? [{ path, fill: false, stroke: true }] : shape!.geometry;
		const shapes = Array.from({ length: count }, (_, index) => ({
			...shape!,
			id: String(index + 1),
			geometry,
			text: { ...shape!.text, plainText: 'Step 1' },
		}));
		return { ...document, pages: [{ ...page!, shapes }] };
	};
	it('leaves room for a thousand double boxes with text', () => {
		const document = many(1000, 'box cap 0', { lineCompound: 1, fill: '#ffffff' });
		const { byteLength } = exportPageSvg(document, 0);
		expect(estimatePageSvgBytes(document, document.pages[0]!, 2 ** 24)).toBeGreaterThan(byteLength);
	});
	it('leaves room for long triple lines with a shadow, and is never less than they take', () => {
		const shadow = { color: '#ff0000', opacity: 1, offsetX: 0.1, offsetY: -0.1, blur: 0 };
		const arcs = Array.from({ length: 1500 }, (_, i) => `A 0.1 0.1 0 0 1 ${(i + 1) / 10} 0`);
		const path = `M 0 0 ${arcs.join(' ')}`;
		expect(() =>
			exportPageSvg(many(6, 'box cap 0', { lineCompound: 4, shadow }, path), 0),
		).not.toThrow();
		const short = `M 0 0 ${arcs.slice(0, 500).join(' ')}`;
		const document = many(2, 'box cap 0', { lineCompound: 4, shadow }, short);
		const { svg, byteLength } = exportPageSvg(document, 0);
		expect(svg.length).toBeGreaterThan(500_000);
		expect(estimatePageSvgBytes(document, document.pages[0]!, 2 ** 24)).toBeGreaterThan(byteLength);
	});
});

describe('the dashes of a line', () => {
	it('start as the core says, in the SVG and the PDF', () => {
		const { svg, width, height } = exportPageSvg(one('dashes', 'box cap 0'), 0);
		const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		const line = root.querySelector('path[stroke-dasharray]')!;
		expect(value(line, 'stroke-dashoffset')).toBe('-0.12');
		// 7 and 5 widths of 0.12 inches: 0.12 before the first dash is 1.32 into the last gap.
		const page = convertSvgPage(root, width, height, new Map());
		expect(page.page!.content).toMatch(/\] 1\.32 d/);
	});
});

describe('the arrowheads of unusual sections', () => {
	it('stand on their own where a stray move-to carries them', () => {
		const lines = paths(draw({}, 'arrows', 'stray before'));
		expect(lines).toHaveLength(2);
		expect(value(lines[0]!, 'marker-start')).toBeNull();
		expect(value(lines[0]!, 'marker-end')).toMatch(/^url/);
		// From one corner of its base to the tip, and to the other corner.
		const [left, up, x, y, right, down] = value(lines[1]!, 'd')!
			.match(/-?[\d.]+(?:e-?\d+)?/g)!
			.map(Number);
		expect([x, y]).toEqual([expect.closeTo(0.2), expect.closeTo(0.8)]);
		const [back, below] = [(left! + right!) / 2, (up! + down!) / 2];
		expect(Math.atan2(y! - below, x! - back)).toBeCloseTo(Math.atan2(0.8, 0.2));
	});
	it.each(['no extent', 'no extent, extended', 'no extent, arrowheads', 'only a move-to'])(
		'%s: paints nothing',
		(name) => {
			for (const path of paths(draw({}, 'arrows', name))) {
				expect(value(path, 'd')).toMatch(/^M [^MLA]*$/);
				expect(value(path, 'marker-start')).toBeNull();
			}
		},
	);
	it('keep the marker of the other end in a PDF', () => {
		const { svg, width, height } = exportPageSvg(one('arrows', 'stray after'), 0);
		const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		const page = convertSvgPage(root, width, height, new Map());
		// The two arrowheads are the only filled areas.
		expect(page.page!.content.match(/(^|\s)f(\s|$)/g)).toHaveLength(2);
	});
});

describe('the glow of a dashed line', () => {
	const glow = { color: '#ff0000', opacity: 1, size: 0.1 };
	it('follows the dashes around a filled shape too, as Visio 16 paints it', () => {
		const halo = draw({}, 'dashes', 'box cap 0', { glow }).querySelector('[data-glow]')!;
		const [area, line] = paths(halo);
		expect(value(area!, 'fill')).not.toBe('none');
		expect(value(line!, 'fill')).toBe('none');
		expect(value(line!, 'stroke-dasharray')).not.toBeNull();
		expect(value(line!, 'stroke-dashoffset')).toBe('-0.12');
		expect(Number(value(line!, 'stroke-width')) - Number(value(area!, 'stroke-width'))).toBeCloseTo(
			0.12,
		);
	});
	it('starts its dashes in a PDF where the line has them', () => {
		const { svg } = exportPageSvg(one('dashes', 'box without fill', { glow }), 0);
		const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		const page = withCopies(root);
		const halo = page.querySelector('[data-glow]')!;
		const opacity = glowCoverage(halo, page, halo.parentElement!);
		// Down the left side, a gap, around the right side, a gap, and back to the start.
		const places = [
			[0, 0.4],
			[0.46, 0],
			[1, 0.3],
			[0.85, 0.8],
			[0.3, 0.8],
		] as const;
		expect(places.map(([x, y]) => opacity(x, y) > 0.5)).toEqual([true, false, true, false, true]);
		// One line width late: the first gap runs from 0.16 to 0.76.
		expect(opacity(0.22, 0)).toBeGreaterThan(0.5);
		expect(opacity(0.22, 0)).toBeCloseTo(opacity(0.7, 0), 0);
	});
});
