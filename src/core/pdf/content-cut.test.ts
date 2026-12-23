import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { insideClip, type ClipBox, type Point } from './content-clip';
import { cutPainted } from './content-cut';
import { PathBuilder } from './content-paths';
import { openPdf } from './index';
import type { PdfPagePath } from './page-content';
import { buildPdf, simplePdf, stream } from './test-support/build';

const page = async (content: string, resources = '') =>
	(await openPdf(simplePdf(content, { resources }))).page(0);

/** A circle around (x, y) from four curves. */
function circle(x: number, y: number, r: number): string {
	const k = r * 0.5523;
	return (
		`${x + r} ${y} m ${x + r} ${y + k} ${x + k} ${y + r} ${x} ${y + r} c ` +
		`${x - k} ${y + r} ${x - r} ${y + k} ${x - r} ${y} c ${x - r} ${y - k} ${x - k} ${y - r} ${x} ${y - r} c ` +
		`${x + k} ${y - r} ${x + r} ${y - k} ${x + r} ${y} c h `
	);
}

/** Whether a path that holds only lines fills the point (given from the page's bottom-left corner). */
function shows(paths: readonly PdfPagePath[], x: number, fromBottom: number): boolean {
	const y = 792 - fromBottom;
	return paths.some((path) => {
		let inside = false;
		let start: Point = [0, 0];
		let last: Point = start;
		for (const segment of path.segments) {
			const next: Point = segment.op === 'Z' ? start : [segment.x, segment.y];
			if (segment.op === 'M') start = next;
			else if (last[1] <= y !== next[1] <= y) {
				const at = last[0] + ((y - last[1]) * (next[0] - last[0])) / (next[1] - last[1]);
				if (at > x) inside = !inside;
			}
			last = next;
		}
		return inside;
	});
}

describe('shapes cut by clipping paths', () => {
	it('cuts a curved shape by a clip with a hole', async () => {
		const { paths, notes } = await page(
			`q ${circle(200, 200, 100)} ${circle(200, 200, 50)} W* n 1 0 0 rg ${circle(280, 200, 90)} f Q`,
		);
		expect(notes).toEqual([]);
		expect(paths).toHaveLength(1);
		expect(paths![0]).toMatchObject({ fill: '#ff0000', x0: expect.closeTo(205, 1) });
		expect(paths![0]!.x1).toBeCloseTo(300, 1);
		expect(shows(paths!, 275, 200)).toBe(true);
		// In the hole, outside the clip, and in the clip beside the shape.
		expect(shows(paths!, 230, 200)).toBe(false);
		expect(shows(paths!, 330, 200)).toBe(false);
		expect(shows(paths!, 120, 200)).toBe(false);
	});

	it('gives what a clip leaves of an outline as a filled shape in its colour', async () => {
		const { paths, notes } = await page(
			`/G gs q ${circle(200, 200, 50)} W n 0 0 1 RG 1 0 0 rg 10 w 100 100 m 300 300 l S Q`,
			'/ExtGState << /G << /CA 0.5 >> >>',
		);
		expect(notes).toEqual([]);
		expect(paths).toHaveLength(1);
		expect(paths![0]).toMatchObject({ fill: '#0000ff', fillAlpha: 0.5, lineWidth: 0 });
		expect(paths![0]!.stroke).toBeUndefined();
		expect(shows(paths!, 200, 200)).toBe(true);
		expect(shows(paths!, 200, 210)).toBe(false);
		expect(shows(paths!, 240, 240)).toBe(false);
	});

	it('cuts a fill and its outline apart, and leaves alone what the clip does not reach', async () => {
		const star = '200 300 m 260 120 l 100 230 l 300 230 l 140 120 l h W n';
		const { paths } = await page(
			`q ${star} 1 0 0 rg 0 0 1 RG 4 w ${circle(200, 200, 60)} B ${circle(200, 200, 15)} B Q`,
		);
		expect(paths!.map(({ fill, stroke }) => [fill, stroke])).toEqual([
			['#ff0000', undefined],
			['#0000ff', undefined],
			['#ff0000', '#0000ff'],
		]);
		expect(paths![2]!.segments[1]!.op).toBe('C');
	});

	it('keeps straight rules and rectangles as rules, for tables', async () => {
		const { rules, paths, notes } = await page(
			`q ${circle(200, 200, 100)} W n 0 0 0 RG 1 w 0 200 m 400 200 l S 150 0 m 150 400 l S ` +
				'0 1 0 rg 180 180 20 20 re f Q ' +
				'q 100 500 m 200 500 l 200 600 l 150 600 l 150 550 l 100 550 l h W n 160 480 100 40 re f Q',
		);
		expect(notes).toEqual([]);
		expect(paths).toEqual([]);
		expect(rules).toMatchObject([
			{ kind: 'line', x0: expect.closeTo(100, 0), x1: expect.closeTo(300, 0), y0: 592 },
			{ kind: 'line', x0: 150, y0: expect.closeTo(792 - 286.6, 0), y1: expect.closeTo(678.6, 0) },
			{ kind: 'rect', x0: 180, x1: 200 },
			{ kind: 'rect', x0: 160, x1: 200, y0: 272, y1: 292 },
		]);
		expect(rules.map((rule) => rule.order)).toEqual([0, 1, 2, 3]);
	});

	it('keeps a small hole in a shape as large as the page', async () => {
		const { paths, rules } = await page(
			'q 0 0 612 792 re 300 300 28 28 re W* n 1 0 0 rg 0 0 612 792 re f Q',
		);
		expect(rules).toEqual([]);
		expect(shows(paths!, 200, 200)).toBe(true);
		expect(shows(paths!, 314, 314)).toBe(false);
	});

	it('draws no side of a rectangle that a rectangular clip cuts off', async () => {
		const { rules, paths } = await page('100 100 100 100 re W n 2 w 150 150 100 30 re S');
		expect(paths).toEqual([]);
		// Two sides reach the clip's edge and the left one lies in it; the right one is outside.
		expect(rules.map(({ x0, x1 }) => [x0, x1])).toEqual([
			[150, 200],
			[150, 200],
			[150, 150],
		]);
	});

	it('works out nested clips once, however many there are', async () => {
		const nested = Array.from({ length: 3000 }, () => `${circle(200, 200, 100)} W n`).join(' ');
		const { paths, notes } = await page(`${nested} ${circle(300, 200, 100)} f`);
		expect(notes).toEqual([]);
		expect(paths).toHaveLength(1);
	});

	it('reports a shape it has no work left to cut', () => {
		const builder = new PathBuilder();
		builder.moveTo(0, 0);
		builder.lineTo(100, 40);
		builder.lineTo(40, 100);
		const clip: ClipBox = {
			...{ x0: 10, y0: 10, x1: 80, y1: 80, rect: false },
			outline: [
				{ op: 'M', x: 10, y: 10 },
				{ op: 'L', x: 80, y: 10 },
				{ op: 'L', x: 20, y: 80 },
				{ op: 'Z' },
			],
		};
		const identity = [1, 0, 0, 1, 0, 0] as [number, number, number, number, number, number];
		const painted = builder.paint(
			identity,
			{
				...{ ctm: identity, fill: '#000000', stroke: '#000000', lineWidth: 1, fillAlpha: 1 },
				...{ strokeAlpha: 1, dash: [], fillPattern: false, strokePattern: false, clip },
			},
			false,
			true,
			false,
		);
		if (!painted || !('cut' in painted)) throw new Error('The clip cuts the triangle.');
		expect(cutPainted(painted.cut, { left: 10 })).toEqual({
			rules: [],
			paths: [],
			leftOut: ['clip'],
		});
	});

	it('measures a shape against every clip of a chain', () => {
		const left: ClipBox = { x0: 0, y0: 0, x1: 10, y1: 10, rect: true };
		const right: ClipBox = { x0: 5, y0: 0, x1: 20, y1: 10, rect: true };
		const both: ClipBox = { x0: 5, y0: 0, x1: 10, y1: 10, rect: false, both: [left, right] };
		expect(insideClip(both, [[7, 5]], 0, 0)).toBe(true);
		expect(insideClip(both, [[3, 5]], 0, 0)).toBe(false);
		expect(insideClip(both, [[12, 5]], 0, 0)).toBe(false);
	});
});

/** A page that draws a 4 x 2 picture (red, then blue below) 200 x 100 points at (100, 100). */
async function picture(clip: string) {
	const samples = Uint8Array.from({ length: 24 }, (_, at) =>
		at % 3 === (at < 12 ? 0 : 2) ? 255 : 0,
	);
	const bytes = buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>',
		'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /XObject << /I 5 0 R >> >> >>',
		stream('', `${clip} 200 0 0 100 100 100 cm /I Do`),
		stream(
			'/Type /XObject /Subtype /Image /Width 4 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
			samples,
		),
	]);
	const { images, notes } = await (await openPdf(bytes)).page(0);
	expect(notes).toEqual([]);
	return images;
}

describe('pictures cut by clipping paths', () => {
	it('crops a picture to a rectangle and keeps its bytes', async () => {
		const [whole] = await picture('');
		const [cropped] = await picture('150 100 75 80 re W n');
		expect(cropped).toMatchObject({ x: 150, y: 612, width: 75, height: 80, pixelWidth: 4 });
		expect(cropped!.crop).toEqual({
			left: expect.closeTo(0.25, 9),
			top: expect.closeTo(0.2, 9),
			right: expect.closeTo(0.375, 9),
			bottom: expect.closeTo(0, 9),
		});
		expect(cropped!.data).toEqual(whole!.data);
		expect(whole!.crop).toBeUndefined();
	});

	it('gives any other clip as transparency, sharp however coarse the picture is', async () => {
		const [cut] = await picture(`${circle(200, 150, 40)} W n`);
		expect(cut!.width).toBeGreaterThanOrEqual(80);
		expect(cut!.width).toBeLessThan(200);
		const { rgb, alpha, width, height } = decodePng(cut!.data!)!;
		expect([width, height]).toEqual([cut!.pixelWidth, cut!.pixelHeight]);
		// The pixel under a point of the page.
		const at = (x: number, y: number) => {
			const column = Math.floor(((x - cut!.x) / cut!.width) * width);
			const row = Math.floor(((792 - y - cut!.y) / cut!.height) * height);
			return row * width + column;
		};
		expect(alpha![at(200, 150)]).toBe(255);
		expect(alpha![at(200, 185)]).toBe(255);
		expect(alpha![at(170, 178)]).toBe(0);
		expect([...rgb.subarray(at(200, 170) * 3, at(200, 170) * 3 + 3)]).toEqual([255, 0, 0]);
		expect([...rgb.subarray(at(200, 130) * 3, at(200, 130) * 3 + 3)]).toEqual([0, 0, 255]);
	});

	it('keeps a small hole in a large picture', async () => {
		const [cut] = await picture('100 100 200 100 re 150 150 5 5 re W* n');
		const { alpha, width } = decodePng(cut!.data!)!;
		expect(alpha![Math.floor(47.5 * 2) * width + 52 * 2]).toBe(0);
	});

	it('leaves out a picture its clip hides, and keeps one it does not reach', async () => {
		expect(await picture('10 10 20 20 re W n')).toEqual([]);
		// The hole of the ring is larger than the picture.
		expect(await picture('0 0 500 500 re 50 50 400 300 re W* n')).toEqual([]);
		const [whole] = await picture('0 0 500 400 re 500 390 20 20 re W n');
		expect(whole).toMatchObject({ pixelWidth: 4, width: 200 });
		expect(whole!.crop).toBeUndefined();
	});
});
