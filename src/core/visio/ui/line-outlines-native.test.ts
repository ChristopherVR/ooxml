import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import native from '../__fixtures__/line-outlines-native.json';
import type { VisioShape } from '../model';
import { parseVsdx } from '../parser';
import { flattenPath } from '../solid-3d';
import { visioCompoundBudget, visioCompoundPath } from './compound-line';
import { extendedOutline, joinedOutline, visioDashedOutline } from './dash-start';
import { visioLineDashLengths } from './line-dash';

type Xy = readonly [number, number];
const url = new URL('../__fixtures__/line-outlines-native.vsdx', import.meta.url);
const document = await parseVsdx(new Uint8Array(readFileSync(url)));

/** The samples of one case that Visio is sure of, in the inches of the shape, and which are dark. */
function samples(page: string, name: string): { shape: VisioShape; points: [Xy, boolean][] } {
	const drawn = document.pages.find((entry) => entry.name === page)!;
	const shape = drawn.shapes.find((entry) => entry.nameU === name)!;
	const found = native.cases.find((entry) => entry.page === page && entry.name === name)!;
	const [ink, sure] = [found.ink, found.sure].map((text) => Buffer.from(text, 'base64'));
	const bit = (bytes: Buffer, index: number) => !!(bytes[index >> 3]! & (128 >> (index & 7)));
	const [a, b, c, d, e, f] = shape.transform;
	const size = a * d - b * c;
	const points: [Xy, boolean][] = [];
	for (let index = 0; index < 48 * 48; index++) {
		if (!bit(sure!, index)) continue;
		const x = 2 * found.column + (4 * (index % 48) + 2.5) / 96 - e;
		const y = drawn.height - 2 * found.row - (4 * Math.floor(index / 48) + 2.5) / 96 - f;
		points.push([[(d * x - c * y) / size, (a * y - b * x) / size], bit(ink!, index)]);
	}
	return { shape, points };
}

/** Whether a path covers a point, by the rule of SVG that counts its turns around it. */
function covers(path: string): (point: Xy) => boolean {
	const parts = flattenPath(path)!;
	return ([x, y]) => {
		let turns = 0;
		for (const { points } of parts)
			points.forEach((from, index) => {
				const to = points[(index + 1) % points.length]!;
				if (from.y <= y === to.y <= y) return;
				const right = from.x + ((y - from.y) / (to.y - from.y)) * (to.x - from.x) > x;
				if (right) turns += to.y > from.y ? 1 : -1;
			});
		return turns !== 0;
	};
}

/** Whether the round or flat dashes of a line reach a point, as SVG paints them. */
function dashesCover({ style, geometry }: VisioShape): (point: Xy) => boolean {
	const outline = visioDashedOutline(geometry[0]!.path, style);
	const step = 0.002;
	// A dot has no length to speak of.
	const dash = visioLineDashLengths(style)!.map((length) => Math.max(length, step));
	const period = dash.reduce((sum, length) => sum + length, 0);
	const inDash = (at: number) => {
		let left = (((at + outline.offset) % period) + period) % period;
		return dash.findIndex((length) => (left -= length) < 0) % 2 === 0;
	};
	const dots: Xy[] = [];
	for (const { points, closed } of flattenPath(outline.path, 48)!) {
		const line = closed ? [...points, points[0]!] : points;
		let length = 0;
		for (let index = 1; index < line.length; index++) {
			const [from, to] = [line[index - 1]!, line[index]!];
			const reach = Math.hypot(to.x - from.x, to.y - from.y);
			for (let at = 0; at < reach; at += step)
				if (inDash(length + at))
					dots.push([
						from.x + ((to.x - from.x) * at) / reach,
						from.y + ((to.y - from.y) * at) / reach,
					]);
			length += reach;
		}
	}
	return ([x, y]) => dots.some(([a, b]) => Math.hypot(a - x, b - y) < style.lineWidth / 2);
}

const wrong = (points: [Xy, boolean][], drawn: (point: Xy) => boolean) =>
	points.filter(([point, dark]) => drawn(point) !== dark).length;

describe('the strands of a compound line', () => {
	const names = native.cases
		.filter(({ page, name }) => page === 'compound' && !/type 5|arrow|thin/.test(name))
		.map(({ name }) => name);
	it.each(names)('%s: cover what Visio 16 paints', (name) => {
		const { shape, points } = samples('compound', name);
		const path = visioCompoundPath(shape.geometry[0]!.path, shape.style, visioCompoundBudget())!;
		expect(wrong(points, covers(path))).toBeLessThanOrEqual(3);
	});
	it('are none for a plain line, one without a width and one that is too detailed', () => {
		const { shape } = samples('compound', 'line type 1');
		const { path } = shape.geometry[0]!;
		const other = (change: object) =>
			visioCompoundPath(path, { ...shape.style, ...change }, visioCompoundBudget());
		expect(samples('compound', 'line type 5').shape.style.lineCompound).toBeUndefined();
		expect(other({ lineCompound: undefined })).toBeUndefined();
		expect(other({ lineWidth: 0 })).toBeUndefined();
		const budget = visioCompoundBudget();
		const zigzag = `M 0 0 ${Array.from({ length: 60_000 }, (_, i) => `L ${i} ${i % 2}`).join(' ')}`;
		expect(visioCompoundPath(zigzag, shape.style, budget)).toBeUndefined();
		// Nor do endless dashes take long.
		const dashed = { ...shape.style, linePattern: 2, lineDash: [1, 1], lineWidth: 1e-7 };
		expect(visioCompoundPath('M 0 0 L 1000 0', dashed, visioCompoundBudget())).toBeUndefined();
	});
});

describe('the dashes of an outline', () => {
	// The ends of flat dashes and the corners in them are for the browser test.
	const names = native.cases
		.filter(({ page, name }) => page === 'dashes' && !/cap [12]/.test(name))
		.map(({ name }) => name);
	it.each(names)('%s: start where Visio 16 starts them', (name) => {
		const { shape, points } = samples('dashes', name);
		expect(wrong(points, dashesCover(shape))).toBeLessThanOrEqual(3);
	});
	it('start with the last piece of a quadratic curve as of the same cubic one', () => {
		const offset = (path: string) =>
			visioDashedOutline(path, { lineWidth: 0.1, lineCap: 'butt' }).offset;
		expect(offset('M 0 0 C 1 0 2 1 2 2 Q 1.5 1.5 0 0')).toBeCloseTo(
			offset('M 0 0 C 1 0 2 1 2 2 C 1.6666667 1.6666667 1 1 0 0'),
			6,
		);
	});
	it('start later by what a cap reaches, and at once in an open line', () => {
		const start = (path: string, lineCap: 'round' | 'square' | 'butt') =>
			visioDashedOutline(path, { lineWidth: 0.1, lineCap });
		const box = 'M 0 0 L 1 0 L 1 1 L 0 1 L 0 0';
		expect(start(box, 'round')).toEqual({
			path: 'M 0 1 L 0 0 L 1 0 L 1 1 L 0 1 Z',
			offset: -0.1,
			closed: true,
		});
		expect(start(box, 'square').offset).toBe(-0.05);
		expect(start(box, 'butt').offset).toBe(0);
		expect(start('M 0 0 L 1 0', 'round')).toEqual({
			path: 'M 0 0 L 1 0',
			offset: 0,
			closed: false,
		});
	});
});

describe('the outline of a line', () => {
	it('is joined where it starts when the section is one closed outline', () => {
		expect(joinedOutline('M 0 0 L 1 0 L 1 1 L 0 0')).toBe('M 0 0 L 1 0 L 1 1 L 0 0 Z');
		for (const path of [
			'M 0 0 L 1 0 L 1 1',
			'M 0 0 L 1 0 L 0 0 M 2 2 L 3 3 L 2 2',
			'M 0 0 L 1 1 Z',
		])
			expect(joinedOutline(path)).toBe(path);
	});
	it('leaves out a part without extent, and keeps its place', () => {
		expect(extendedOutline('M 1 2 L 1 2')).toBe('M 1 2');
		expect(extendedOutline('M 0 0 L 1 0 M 1 2 L 1 2 L 1 2 M 3 3 L 4 4')).toBe(
			'M 0 0 L 1 0 M 1 2 M 3 3 L 4 4',
		);
		for (const path of ['M 1 2 L 1 2 L 1 3', 'M 1 2 L 1 20', 'M 0 0 L 0.001 0'])
			expect(extendedOutline(path)).toBe(path);
	});
});
