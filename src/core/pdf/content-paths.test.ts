import { describe, expect, it } from 'vitest';
import { openPdf } from './index';
import { buildPdf, simplePdf, stream } from './test-support/build';

const page = async (content: string, resources = '') =>
	(await openPdf(simplePdf(content, { resources }))).page(0);

describe('painted paths', () => {
	it('returns curves, diagonals and polygons as paths in reading coordinates', async () => {
		const result = await page(
			'1 0 0 rg 100 700 m 150 750 200 750 250 700 c f ' +
				'0 0 1 RG 2 w 100 600 m 200 500 l S ' +
				'0 1 0 rg 300 600 m 400 600 l 350 500 l f* ' +
				'0 0 0 rg 72 72 100 20 re f',
		);
		expect(result.paths).toHaveLength(3);
		const [curve, diagonal, triangle] = result.paths!;
		expect(curve).toMatchObject({ fill: '#ff0000', x0: 100, y0: 42, x1: 250, y1: 92 });
		expect(curve!.segments).toEqual([
			{ op: 'M', x: 100, y: 92 },
			{ op: 'C', x1: 150, y1: 42, x2: 200, y2: 42, x: 250, y: 92 },
		]);
		expect(curve!.stroke).toBeUndefined();
		expect(diagonal).toMatchObject({ stroke: '#0000ff', lineWidth: 2 });
		expect(diagonal!.fill).toBeUndefined();
		expect(triangle).toMatchObject({ fill: '#00ff00', evenOdd: true });
		// The rectangle stays a rule, for tables and shading.
		expect(result.rules).toEqual([
			expect.objectContaining({ kind: 'rect', x0: 72, y0: 700, x1: 172, y1: 720, filled: true }),
		]);
		expect(result.notes).toEqual([]);
	});

	it('keeps outline colours, opacity and dashes, and closes rectangles drawn with lines', async () => {
		const result = await page(
			'/GS1 gs 1 1 0 rg 0 0 1 RG [3 2] 0 d 100 100 50 50 re B ' +
				'[] 0 d 300 300 m 400 300 l 400 350 l 300 350 l h S',
			'/ExtGState << /GS1 << /ca 0.5 >> >>',
		);
		expect(result.rules[0]).toMatchObject({
			kind: 'rect',
			color: '#ffff00',
			strokeColor: '#0000ff',
			alpha: 0.5,
			dash: [3, 2],
		});
		// Four edges: the closing one included.
		expect(result.rules.slice(1).map((rule) => rule.kind)).toEqual([
			'line',
			'line',
			'line',
			'line',
		]);
		expect(result.paths).toEqual([]);
	});

	it('reports shadings and patterns it cannot read, and paints nothing beside a clip', async () => {
		const result = await page(
			'q 0 0 612 792 re W n 1 0 0 rg 100 100 m 150 150 l 200 100 l f Q ' +
				'q 100 100 m 150 100 125 150 100 150 c h W n 0 0 1 rg 90 160 m 300 300 l 90 300 l f Q ' +
				'/Pattern cs /P1 scn 100 400 m 150 450 l 200 400 l f ' +
				'/Sh1 sh',
		);
		expect(result.paths).toHaveLength(1);
		expect(result.notes).toEqual([
			'Vector drawings (2 shapes) were left out: pattern fills are not supported, shadings (gradients) are not supported.',
		]);
	});

	it('gives what a clip that is not a rectangle leaves of a filled shape', async () => {
		const triangle = '100 100 m 150 100 l 125 150 l h W n';
		const result = await page(
			// A polygon across the clip, one inside it, one beside it, and a rectangle over all of it.
			`q ${triangle} 1 0 0 rg 90 90 m 300 300 l 90 300 l f Q ` +
				`q ${triangle} 0 1 0 rg 120 110 m 130 110 l 125 120 l f Q ` +
				`q ${triangle} 200 200 m 210 200 l 205 220 l f Q ` +
				`q 0 0 612 792 re W n 300 300 m 350 400 400 400 400 300 c h W* n 0 0 1 rg 290 290 200 200 re f Q`,
		);
		expect(result.notes).toEqual([]);
		expect(result.rules).toEqual([]);
		const [cut, inside, region] = result.paths!;
		expect(result.paths).toHaveLength(3);
		expect(cut).toMatchObject({
			fill: '#ff0000',
			x0: expect.closeTo(100, 6),
			y0: expect.closeTo(642, 6),
			x1: expect.closeTo(400 / 3, 6),
			y1: expect.closeTo(692, 6),
		});
		expect(inside).toMatchObject({ fill: '#00ff00', x0: 120, x1: 130 });
		expect(region).toMatchObject({ fill: '#0000ff', evenOdd: true, x0: 300, x1: 400 });
		expect(region!.segments.map((segment) => segment.op)).toEqual(['M', 'C', 'Z']);
	});

	it('cuts a rectangle by nested polygons, and by a dented one', async () => {
		const result = await page(
			'q 100 100 m 200 100 l 150 200 l h W n 0 0 150 792 re W n 1 0 0 rg 0 0 300 300 re f Q ' +
				'q 100 100 m 200 100 l 200 200 l 150 120 l 100 200 l h W n 90 150 200 200 re f Q ' +
				'q 10 10 m 20 10 l 15 20 l h W n 40 40 m 50 40 l 45 50 l h W n 0 0 90 90 re f Q',
		);
		expect(result.paths).toHaveLength(2);
		expect(result.paths![0]).toMatchObject({
			x0: expect.closeTo(100, 6),
			y0: expect.closeTo(592, 6),
			x1: expect.closeTo(150, 6),
			y1: expect.closeTo(692, 6),
		});
		// The dent leaves two parts, and the last two clips do not meet.
		const dented = result.paths![1]!;
		expect(dented.segments.filter((segment) => segment.op === 'M')).toHaveLength(2);
		expect(dented).toMatchObject({ x0: 100, y0: 592, x1: 200, y1: 642 });
		expect(result.rules).toEqual([]);
	});

	it('paints nothing through clips that do not meet', async () => {
		const result = await page(
			'q 0 0 10 100 re W n 50 0 10 100 re W n 10 10 m 50 10 l 30 90 l h W n ' +
				'1 0 0 rg 0 0 100 100 re f 0 0 m 100 0 l 50 90 l f Q',
		);
		expect(result.paths).toEqual([]);
		expect(result.rules).toEqual([]);
		expect(result.notes).toEqual([]);
	});

	it('gives a form drawing the colour of the content that draws it', async () => {
		const bytes = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>',
			'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /XObject << /Fm 5 0 R >> >> >>',
			stream('', '0 0 1 rg q 1 0 0 1 100 100 cm /Fm Do Q'),
			stream('/Type /XObject /Subtype /Form /BBox [0 0 100 100]', '0 0 m 50 100 l 100 0 l f'),
		]);
		const result = await (await openPdf(bytes)).page(0);
		expect(result.paths).toEqual([
			expect.objectContaining({ fill: '#0000ff', x0: 100, y0: 592, x1: 200, y1: 692 }),
		]);
	});
});
