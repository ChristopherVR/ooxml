import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { PdfDocument } from './document';
import { openPdf } from './index';
import type { PdfPageImage } from './page-content';
import { buildPdf, stream } from './test-support/build';
import { meshStream, type MeshRecord } from './test-support/mesh';

const RED = [1, 0, 0];
const GREEN = [0, 1, 0];
const BLUE = [0, 0, 1];
const WHITE = [1, 1, 1];

const vertex = (x: number, y: number, color: number[], flag = 0): MeshRecord => ({
	flag,
	points: [[x, y]],
	colors: [color],
});
const triangle = [vertex(100, 100, RED), vertex(200, 100, GREEN), vertex(100, 200, BLUE)];
/** The edge of a square patch: up its left side, over the top, down the right side and back. */
const square = (x: number, y: number, size: number): [number, number][] => {
	const [a, b, c] = [size / 3, (size * 2) / 3, size];
	const around = [
		[0, 0],
		[0, a],
		[0, b],
		[0, c],
		[a, c],
		[b, c],
		[c, c],
		[c, b],
		[c, a],
		[c, 0],
		[b, 0],
		[a, 0],
	];
	return around.map(([dx, dy]) => [x + dx!, y + dy!]);
};

const pdf = (shading: string | Uint8Array, content: string, pattern = '') =>
	buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>',
		'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /Shading << /S 5 0 R >> ' +
			`/Pattern << /P << /PatternType 2 /Shading 5 0 R ${pattern} >> >> /ExtGState << /G << /ca 0.5 >> >> >> >>`,
		`<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
		shading,
	]);

const page = async (...args: Parameters<typeof pdf>) => (await openPdf(pdf(...args))).page(0);

/** Red, green, blue and opacity of the pixel at a point of the page (from its bottom-left corner). */
function pixel(image: PdfPageImage, x: number, y: number): number[] {
	const { width, height, rgb, alpha } = decodePng(image.data!)!;
	const column = Math.floor(((x - image.x) / image.width) * width);
	const row = Math.floor(((300 - y - image.y) / image.height) * height);
	if (column < 0 || row < 0 || column >= width || row >= height) return [0, 0, 0, 0];
	const at = row * width + column;
	return [...rgb.subarray(at * 3, at * 3 + 3), alpha ? alpha[at]! : 255];
}

/** Each value within 10 of what is expected: pixels lie a little beside the points asked for. */
const close = (color: number[]) => color.map((value) => expect.closeTo(value, -1.3));

describe('mesh shadings', () => {
	it('paints free triangles, each vertex flag continuing the one before', async () => {
		const { images, notes } = await page(
			meshStream(4, [...triangle, vertex(200, 200, WHITE, 1), vertex(250, 100, RED, 2)]),
			'/S sh',
		);
		expect(notes).toEqual([]);
		expect(images).toHaveLength(1);
		const [image] = images as [PdfPageImage];
		expect(image).toMatchObject({ format: 'png', shading: true });
		expect(image.x).toBeCloseTo(100, 1);
		expect(Math.ceil(image.width)).toBe(151);
		expect(pixel(image, 101, 101)).toEqual(close([250, 2, 2, 255]));
		expect(pixel(image, 150, 101)).toEqual(close([127, 127, 2, 255]));
		// The second triangle (green, blue, white), then green, white and red.
		expect(pixel(image, 198, 197)).toEqual(close([248, 253, 253, 255]));
		expect(pixel(image, 246, 102)).toEqual(close([240, 20, 5, 255]));
		expect(pixel(image, 240, 190)[3]).toBe(0);
	});

	it('paints a lattice of rows', async () => {
		const colors = [RED, GREEN, BLUE, GREEN, BLUE, RED];
		const { images } = await page(
			meshStream(
				5,
				colors.map((color, at) => vertex(50 + (at % 3) * 50, 50 + Math.floor(at / 3) * 50, color)),
				{ more: '/VerticesPerRow 3', coordinateBits: 32, componentBits: 16 },
			),
			'/S sh',
		);
		expect(pixel(images[0]!, 100, 51)).toEqual(close([2, 250, 2, 255]));
		expect(pixel(images[0]!, 125, 51)).toEqual(close([2, 125, 125, 255]));
		expect(pixel(images[0]!, 149, 99)).toEqual(close([245, 2, 8, 255]));
	});

	it('paints Coons and tensor patches, and a patch that shares an edge', async () => {
		const first = { points: square(50, 50, 90), colors: [RED, GREEN, BLUE, WHITE] };
		// Continues from the right edge, which runs down from (140, 140) to (140, 50).
		const next: MeshRecord = {
			flag: 2,
			points: [
				[170, 50],
				[200, 50],
				[230, 50],
				[230, 80],
				[230, 110],
				[230, 140],
				[200, 140],
				[170, 140],
			],
			colors: [RED, GREEN],
		};
		const inner: [number, number][] = [
			[80, 80],
			[80, 110],
			[110, 110],
			[110, 80],
		];
		const tensor = { ...first, points: [...first.points, ...inner] };
		for (const [type, records] of [
			[6, [first, next]],
			[7, [tensor]],
		] as const) {
			const { images, notes } = await page(meshStream(type, records, { flagBits: 2 }), '/S sh');
			expect(notes).toEqual([]);
			const [image] = images as [PdfPageImage];
			expect(pixel(image, 51, 51)).toEqual(close([250, 3, 3, 255]));
			expect(pixel(image, 51, 139)).toEqual(close([3, 250, 3, 255]));
			expect(pixel(image, 139, 139)).toEqual(close([3, 3, 250, 255]));
			// The middle is the mean of the four corners.
			expect(pixel(image, 95, 95)).toEqual(close([127, 127, 127, 255]));
			if (type === 7) continue;
			expect(pixel(image, 141, 139)).toEqual(close([3, 3, 250, 255]));
			expect(pixel(image, 229, 51)).toEqual(close([250, 5, 5, 255]));
			expect(pixel(image, 229, 139)).toEqual(close([3, 250, 3, 255]));
		}
	});

	it('takes colours from a function and from CMYK, between the corners too', async () => {
		const steps =
			'/Function << /FunctionType 3 /Domain [0 1] /Bounds [0.5] /Encode [0 1 0 1] /Functions [' +
			'<< /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [1 0 0] /N 1 >> ' +
			'<< /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >>] >>';
		const { images } = await page(
			meshStream(4, [vertex(50, 50, [0]), vertex(250, 50, [1]), vertex(50, 250, [0])], {
				components: 1,
				more: steps,
			}),
			'/S sh',
		);
		// A step stays one: nothing is mixed from the colours of the corners.
		expect(pixel(images[0]!, 140, 60)).toEqual([255, 0, 0, 255]);
		expect(pixel(images[0]!, 160, 60)).toEqual([0, 0, 255, 255]);
		const cmyk = await page(
			meshStream(
				4,
				[
					vertex(50, 50, [1, 0, 0, 0]),
					vertex(250, 50, [1, 0, 0, 0]),
					vertex(50, 250, [1, 0, 0, 1]),
				],
				{ components: 4, space: '/DeviceCMYK' },
			),
			'/S sh',
		);
		expect(pixel(cmyk.images[0]!, 55, 52)).toEqual(close([0, 250, 250, 255]));
		expect(pixel(cmyk.images[0]!, 52, 150)).toEqual(close([0, 127, 127, 255]));
	});

	it('paints through the clip, at the fill opacity, inside its own box', async () => {
		const wide = [vertex(0, 0, RED), vertex(300, 0, RED), vertex(0, 300, RED)];
		const { images, notes } = await page(
			meshStream(4, wide, { more: '/BBox [0 0 80 300]' }),
			'/G gs 40 40 m 120 40 l 120 60 l 60 60 l 60 120 l 40 120 l h W n /S sh',
		);
		expect(notes).toEqual([]);
		const [image] = images as [PdfPageImage];
		expect(pixel(image, 50, 50)).toEqual([255, 0, 0, 128]);
		expect(pixel(image, 50, 110)[3]).toBe(128);
		// The dent of the clip, and beyond the shading's box.
		expect(pixel(image, 70, 80)[3]).toBe(0);
		expect(pixel(image, 100, 50)[3]).toBe(0);
	});

	it('fills a path with a mesh pattern, placed by the page and not by the current matrix', async () => {
		const { images, rules, notes } = await page(
			meshStream(4, triangle, { more: '/Background [1 1 0]' }),
			'/Pattern cs /P scn 0 0 1 RG 2 0 0 2 0 0 cm 20 20 60 60 re B',
			'/Matrix [1 0 0 1 -40 -40]',
		);
		expect(notes).toEqual([]);
		// The square from 40 to 160: the triangle from 60 to 160 on the pattern's background.
		const [image] = images as [PdfPageImage];
		expect(image).toMatchObject({ x: 40, y: 140, width: 120, height: 120 });
		expect(pixel(image, 62, 62)).toEqual(close([250, 5, 5, 255]));
		expect(pixel(image, 50, 50)).toEqual([255, 255, 0, 255]);
		expect(pixel(image, 150, 150)).toEqual([255, 255, 0, 255]);
		// The outline of the shape is still drawn.
		expect(rules).toMatchObject([{ kind: 'rect', filled: false, stroked: true, color: '#0000ff' }]);
	});

	it('paints nothing outside the page or without pictures, and reports what it cannot read', async () => {
		const mesh = meshStream(4, triangle);
		expect((await page(mesh, '1 0 0 1 400 0 cm /S sh')).images).toEqual([]);
		const without = await (await openPdf(pdf(mesh, '/S sh'))).page(0, { images: false });
		expect(without.images).toEqual([]);
		expect(without.notes).toEqual([]);
		for (const bad of [
			meshStream(4, triangle, { space: '[/Lab << /WhitePoint [0.95 1 1.09] >>]' }),
			meshStream(4, triangle, { more: '/Function << /FunctionType 4 >>' }),
			meshStream(5, triangle, { more: '/VerticesPerRow 1' }),
			meshStream(4, triangle, { flagBits: 3 }),
			'<< /ShadingType 6 /ColorSpace /DeviceRGB >>',
		]) {
			const { images, notes } = await page(bad, '/S sh');
			expect(images).toEqual([]);
			expect(notes.join()).toContain('shadings (gradients) are not supported');
		}
		// A stream cut off in a triangle keeps the triangles before it.
		const cut = await page(meshStream(4, [...triangle, vertex(200, 200, WHITE)]), '/S sh');
		expect(cut.images).toHaveLength(1);
	});

	it('bounds the pixels and the work of a page that paints one mesh over and over', async () => {
		const huge = [vertex(0, 0, RED), vertex(300, 0, RED), vertex(0, 300, RED)];
		const records = Array.from({ length: 2000 }, () => huge).flat();
		const document = await PdfDocument.open(
			pdf(meshStream(4, records), '1 0 0 1 0 0 cm /S sh '.repeat(500)),
		);
		const { ContentReader } = await import('./content');
		const reader = new ContentReader(document, [1, 0, 0, 1, 0, 0], true, {
			width: 300,
			height: 300,
		});
		document.work.imageLeft = 40_000_000;
		await reader.run(
			await document.streamBytes(
				(await document.resolve(document.pages[0]!.dict.get('Contents'))) as never,
			),
			document.pages[0]!.resources,
			[1, 0, 0, 1, 0, 0],
		);
		expect(reader.result.drawings.get('shading')).toBeGreaterThan(400);
		// Once the work is spent nothing more is painted.
		expect(document.work.imageLeft).toBeGreaterThan(-5_000_000);
	});

	it('charges what a mesh keeps in memory, and refuses one it would read only in part', async () => {
		const zeros = (length: number) =>
			stream(
				'/ShadingType 4 /ColorSpace /DeviceGray /BitsPerCoordinate 1 /BitsPerComponent 1 ' +
					'/BitsPerFlag 2 /Decode [0 1 0 1 0 1]',
				new Uint8Array(length),
			);
		const { meshPicture } = await import('./content-mesh');
		const read = async (bytes: Uint8Array) => {
			const document = await PdfDocument.open(pdf(bytes, ''));
			const before = document.work.keptBytesLeft;
			const shadings = await document.dict(document.pages[0]!.resources.get('Shading'));
			const picture = await meshPicture(document, shadings!.get('S'), {
				...{ matrix: [1, 0, 0, 1, 0, 0], clip: undefined, alpha: 1 },
				...{ size: { width: 300, height: 300 }, budget: { left: 100_000_000 } },
			});
			return [picture, before - document.work.keptBytesLeft];
		};
		// One byte a vertex: two coordinates, a colour and a triangle corner, as numbers.
		expect(await read(zeros(30_000))).toEqual(['none', 30_000 * 4 * 8]);
		expect((await read(zeros(1_100_000)))[0]).toBe('shading');
	});

	it('reports nothing under a clip that lets nothing through, and a path too long to cut', async () => {
		const shading = meshStream(4, triangle);
		const empty = await page(shading, '0 0 9 9 re W n 20 20 9 9 re W n /S sh');
		expect([empty.images, empty.notes]).toEqual([[], []]);
		const long = await page(shading, `/Pattern cs /P scn 0 0 m ${'9 0 0 9 9 9 c '.repeat(5000)} f`);
		expect(long.images).toEqual([]);
		expect(long.notes.join()).toContain('too many segments');
	});
});
