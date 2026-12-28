import { describe, expect, it } from 'vitest';
import { PdfFallback } from './pdf-svg-style';
import { drawSvgSubtree } from './pdf-svg';
import { parseSvgMarkup } from './pdf-svg-dom';
import { PdfVectorPage } from './pdf-vector';
import { isRectanglePath, parsePath, pathEnds, pathOperators } from './pdf-path';

describe('parsePath', () => {
	it('recognizes a rectangular metafile clip without accepting a second drawn subpath', () => {
		expect(isRectanglePath(parsePath('M0 0l41.08 0 0 37.68-41.08 0zm0 0')!)).toBe(true);
		expect(isRectanglePath(parsePath('M0 0V3H4V0Z')!)).toBe(true);
		expect(isRectanglePath(parsePath('M0 0L4 0L4 3L1 3Z')!)).toBe(false);
		expect(isRectanglePath(parsePath('M0 0H4V3H0ZM1 1H2V2Z')!)).toBe(false);
	});
	it('recognizes a relative rectangular clip whose last corner drifts by a rounding error', () => {
		// 1218.46 + 876.51 - 876.51 is 1218.4600000000003 in binary floating point.
		expect(isRectanglePath(parsePath('M1218.46 0l876.51 0 0 316.85-876.51 0zm0 0')!)).toBe(true);
		expect(isRectanglePath(parsePath('M1218.46 0l876.51 0 0 316.85-876.5 0zm0 0')!)).toBe(false);
	});
	it('makes relative, shorthand and arc commands absolute cubic or line segments', () => {
		const segments = parsePath('m 1 1 h 2 v 2 q 1 1 2 0 a 1 1 0 0 1 2 0 z')!;
		expect(segments[0]).toEqual({ t: 'M', x: 1, y: 1 });
		expect(segments[1]).toEqual({ t: 'L', x: 3, y: 1 });
		expect(segments[2]).toEqual({ t: 'L', x: 3, y: 3 });
		expect(segments.at(-1)).toEqual({ t: 'Z' });
		expect(segments.filter((s) => s.t === 'C').length).toBeGreaterThanOrEqual(3);
		expect(pathOperators(segments).at(-1)).toBe('h');
	});

	it('rejects malformed or oversized data and reports the ends', () => {
		expect(parsePath('L 1')).toBeUndefined();
		expect(parsePath('M 0 0 ' + 'L 1 1 '.repeat(400_000))).toBeUndefined();
		const ends = pathEnds(parsePath('M 0 0 L 1 0 L 1 1')!);
		expect(ends.start!.angle).toBeCloseTo(0);
		expect(ends.end!.angle).toBeCloseTo(Math.PI / 2);
		// A lone move-to has no direction, and the other end keeps its own.
		const stray = pathEnds(parsePath('M 0 0 L 1 0 M 2 2')!);
		expect([stray.start!.x, stray.end]).toEqual([0, undefined]);
	});
});

it('writes the rounded relative clip and its paint into the restricted PDF vector path', async () => {
	const paint = async (d: string) => {
		const page = new PdfVectorPage(2500, 600);
		const svg = (await parseSvgMarkup(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs><clipPath id="clip"><path d="${d}"/></clipPath></defs><g clip-path="url(#clip)"><rect x="1000" y="10" width="1300" height="100" fill="black"/></g></svg>`,
		))!;
		drawSvgSubtree(page, svg, new Map(), undefined, 1, false);
		return page.content;
	};
	await expect(paint('M1218.46 0l876.51 0 0 316.85-876.51 0zm0 0')).resolves.toMatch(
		/1218\.46 0 m\n2094\.97 0 l\n2094\.97 316\.85 l\n1218\.46 316\.85 l\nh\n1218\.46 0 m\nW n[\s\S]*1000 10 m\n2300 10 l\n2300 110 l\n1000 110 l\nh\nf/u,
	);
	await expect(paint('M1218.46 0l876.51 0 0 316.85-876.5099994 0zm0 0')).rejects.toThrow(
		PdfFallback,
	);
});
