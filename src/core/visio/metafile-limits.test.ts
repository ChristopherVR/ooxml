import { convertMetafileToSvgTree } from 'emf-converter';
import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { emf, polygon16, record } from './emf-admission.test-fixtures';
import { convertMetafileToImage } from './metafile-image';
import { inspectMetafileImage } from './metafile-markup';
import { rasterPixels } from './metafile-pixels';
import { playedMetafile } from './metafile-played';
import {
	metafileDrawing,
	placed,
	plus,
	plusBrush,
	plusObject,
	plusRecord,
	tangle,
	windowsMetafile,
	wmfCarrying,
	wmfRecord,
} from './metafile-test-fixtures';
import { parseVsdx } from './index';
import type { VisioShape } from './model';
import { assertViewableDocument } from './ui/scene-validation';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;
const SIDE = 1500;
/** A metafile of 1,500 by 1,500 pixels. */
function picture(...records: Uint8Array[]): Uint8Array {
	const bytes = emf(records);
	const view = new DataView(bytes.buffer);
	for (const [at, value] of [
		[16, SIDE - 1],
		[20, SIDE - 1],
		[32, SIDE * 10],
		[36, SIDE * 10],
	])
		view.setInt32(at!, value!, true);
	return bytes;
}
/** A coast line of `count` points around the middle. */
const coast = (count: number) =>
	polygon16(
		Array.from({ length: count }, (_, index) => {
			const angle = (index / count) * 2 * Math.PI;
			const reach = 600 + 40 * Math.sin(index * 0.7) + 30 * Math.sin(index * 2.3);
			return [Math.trunc(750 + reach * Math.cos(angle)), Math.trunc(750 + reach * Math.sin(angle))];
		}),
	);
const brush = (style: number, color: number) => [record(39, [2, style, color, 3]), record(37, [2])];
const hatch = brush(2, 0xff);
const box = (...edges: number[]) => record(43, edges);
const clipPath = (figure: Uint8Array) => [record(59), figure, record(60), record(67, [1])];
function mesh(side: number): Uint8Array {
	const corners: number[] = [];
	const triangles: number[] = [];
	for (let y = 0; y <= side; y++)
		for (let x = 0; x <= side; x++) corners.push(100 + x * 20, 100 + y * 20, x * 7000, 0xff000000);
	for (let y = 0; y < side; y++)
		for (let x = 0; x < side; x++) {
			const at = y * (side + 1) + x;
			triangles.push(at, at + 1, at + side + 1, at + 1, at + side + 2, at + side + 1);
		}
	return record(118, [
		0,
		0,
		SIDE,
		SIDE,
		corners.length / 4,
		triangles.length / 3,
		2,
		...corners,
		...triangles,
	]);
}
const float = (value: number) => new Uint32Array(new Float32Array([value]).buffer)[0]!;
function pathGradient(count: number): Uint8Array {
	const points = Array.from({ length: count }, (_, index) => {
		const angle = (index / count) * 2 * Math.PI;
		return [float(750 + 700 * Math.cos(angle)), float(750 + 700 * Math.sin(angle))];
	}).flat();
	const colors = Array.from({ length: count }, (_, index) => (0xff000000 | (index * 99991)) >>> 0);
	return plus(
		plusBrush([3, 0, 0, 0xffff0000, float(750), float(750), count, ...colors, count, ...points]),
		plusRecord(0x400a, 0x4000, [1, 1, 0, SIDE | (SIDE << 16)]),
	);
}
const text = record(22, [0]);
/** As a picture, or as shapes when it is simple enough. */
const isShown = ({ image, foreignVector }: VisioShape) => !!(image ?? foreignVector);
/** The notices about metafiles. */
const notices = ({ diagnostics }: Awaited<ReturnType<typeof parseVsdx>>) =>
	diagnostics.map(({ code }) => code).filter((code) => code.startsWith('emf-'));

describe('ordinary metafiles that take real work', () => {
	it.each([
		['a hatched map of 3,000 points', picture(text, ...hatch, coast(3000))],
		[
			'plain fills with a small hatched legend',
			picture(text, ...hatch, box(10, 10, 60, 40), ...brush(0, 0xff00), coast(6000)),
		],
		['a clip path of 2,400 points', picture(text, ...clipPath(coast(2400)), box(0, 0, SIDE, SIDE))],
		[
			'a polygon of 2,600 points after a raster operation',
			picture(text, record(20, [7]), box(10, 10, 300, 300), record(20, [13]), coast(2600)),
		],
		['a mesh of 162 small gradient triangles', picture(text, mesh(9))],
		['a path gradient of 100 points', picture(text, pathGradient(100))],
	])('draws %s', async (_name, bytes) => {
		const result = await convertMetafileToImage(bytes, metafileConverter, 10_000);
		if ('failure' in result) throw new Error(result.failure);
		expect(result.image.bytes.length).toBeGreaterThan(5000);
		expect(inspectMetafileImage(result.image.bytes)?.pixels).toBe(result.pixels);
	});
});

it('draws a Windows metafile inside an EMF+ picture', async () => {
	const inner = placed(
		windowsMetafile(
			wmfRecord(0x020b, [0, 0]),
			wmfRecord(0x020c, [100, 100]),
			wmfRecord(0x02fc, [0, 0xff, 0, 0]),
			wmfRecord(0x012d, [0]),
			wmfRecord(0x041b, [100, 100, 0, 0]),
		),
	);
	const PLACEABLE = 2;
	const data = new Uint8Array(Math.ceil(inner.length / 4) * 4);
	data.set(inner);
	const outer = picture(
		plus(
			plusObject(5, [2, PLACEABLE, inner.length, ...new Uint32Array(data.buffer)]),
			plusRecord(0x401a, 0x4001, [0, 2, 0, 0, float(100), float(100), 0, SIDE | (SIDE << 16)]),
		),
	);
	const model = await parseVsdx(await metafileDrawing([outer]), { metafileConverter });
	expect(notices(model)).not.toContain('emf-picture-content');
	const markup = new TextDecoder().decode(model.pages[0]!.shapes[0]!.image!.bytes);
	const [, inside] = /href="data:image\/svg\+xml;base64,([^"]+)"/u.exec(markup)!;
	expect(atob(inside!)).toContain('fill="#ff0000"');
	expect(() => assertViewableDocument(model)).not.toThrow();
});

describe('metafiles that ask for too much', () => {
	const dotted = [record(38, [1, 2, 1, 0, 0]), record(37, [1]), record(27, [0, 700])];
	const far = record(54, [2e9, 700]);
	const hostile: [string, Uint8Array][] = [
		['a dotted line to x = 2e9', picture(text, ...dotted, far)],
		['the same line as a raster operation', picture(text, record(20, [7]), ...dotted, far)],
		['a hatched rectangle of 1e7 units', picture(text, ...hatch, box(0, 0, 1e7, 1e7))],
		['a tangle as clip path', picture(text, ...clipPath(polygon16(tangle(40_000, SIDE))))],
		['a hatched tangle', picture(text, ...hatch, polygon16(tangle(40_000, SIDE)))],
	];
	it.each(hostile)('shows the picture beside %s', async (_name, bytes) => {
		const started = performance.now();
		const model = await parseVsdx(await metafileDrawing([bytes, picture(text, coast(9))]), {
			metafileConverter,
		});
		expect(performance.now() - started).toBeLessThan(6000);
		expect(isShown(model.pages[0]!.shapes[1]!)).toBe(true);
		expect(() => assertViewableDocument(model)).not.toThrow();
	});
	it('shows the picture behind two of them, and says once why each is missing', async () => {
		const files = Array.from({ length: 2 }, (_, index) =>
			picture(text, ...hatch, polygon16(tangle(50_000 + index, SIDE))),
		);
		const input = await metafileDrawing([...files, picture(text, coast(9))]);
		// These tangles have distinct lengths. On faster hosts the converter can finish
		// before its deadline, leaving an SVG that exceeds the output limit instead.
		const finished = new Set<number>();
		const model = await parseVsdx(input, {
			metafileConverter: async (bytes, options) => {
				const tree = await metafileConverter(bytes, options);
				finished.add(bytes.byteLength);
				return tree;
			},
		});
		expect(model.pages[0]!.shapes.map(isShown)).toEqual([...files.map(() => false), true]);
		expect(notices(model)).toEqual([
			...files.map((file) =>
				finished.has(file.byteLength) ? 'emf-picture-output' : 'emf-picture-time',
			),
			'emf-limited-rendering',
		]);
	}, 15_000);
	it('reports a deadline and an oversized result against the right pictures', async () => {
		const late = picture(text, coast(3));
		const oversized = picture(text, coast(4));
		const model = await parseVsdx(await metafileDrawing([late, oversized]), {
			metafileConverter: async (bytes, { maxWidth }) => {
				if (bytes.byteLength === late.byteLength) throw new DOMException('Late', 'TimeoutError');
				return { tag: 'svg', attrs: { width: maxWidth + 1, height: 1 } };
			},
		});
		expect(model.pages[0]!.shapes.map(isShown)).toEqual([false, false]);
		expect(model.diagnostics.filter(({ code }) => code.startsWith('emf-'))).toMatchObject([
			{ code: 'emf-picture-time', part: 'visio/media/0.emf' },
			{ code: 'emf-picture-output', part: 'visio/media/1.emf' },
		]);
	});
	it('draws the metafile Windows plays, or the Windows one when that copy is damaged', () => {
		const inner = emf([record(59), polygon16(tangle(2500)), record(60), record(67, [1])]);
		expect(playedMetafile(wmfCarrying(inner))).toEqual(inner);
		expect(playedMetafile(wmfCarrying(inner, { placeable: true }))).toEqual(inner);
		const damaged = wmfCarrying(inner, { missing: 1 });
		expect(playedMetafile(damaged)).toBe(damaged);
	});
});

/** A PNG whose header states `width` by `height`; `salt` makes it a different file. */
function claims(width: number, height: number, salt = 0): string {
	const png = encodePng(1, 1, new Uint8Array(3).fill(salt));
	const view = new DataView(png.buffer, png.byteOffset);
	view.setUint32(16, width);
	view.setUint32(20, height);
	return `data:image/png;base64,${btoa(String.fromCharCode(...png))}`;
}
const converterOf =
	(pictures: (index: number) => string[]): VisioMetafileTreeConverter =>
	async (bytes) => ({
		tag: 'svg',
		attrs: { width: 4, height: 4 },
		children: pictures(new DataView(bytes).getUint32(128, true)).map((href) => ({
			tag: 'image',
			attrs: { href },
		})),
	});

describe('the pixels of the pictures in a metafile', () => {
	const numbered = (count: number) =>
		Array.from({ length: count }, (_, index) => emf([text, record(39, [index, 0, 0, 0])]));
	const parse = async (count: number, pictures: (index: number) => string[]) =>
		parseVsdx(await metafileDrawing(numbered(count)), { metafileConverter: converterOf(pictures) });

	it('are limited in one metafile, the same picture counted once', async () => {
		const many = await parse(1, () => [0, 1, 2].map((salt) => claims(4000, 4000, salt)));
		expect(notices(many)).toEqual(['emf-picture-pixels']);
		const same = await parse(1, () => Array<string>(40).fill(claims(4000, 4000)));
		expect(same.pages[0]!.shapes[0]!.image).toBeDefined();
		expect(() => assertViewableDocument(same)).not.toThrow();
	});
	it('are limited in a document, and the metafiles without any are still drawn', async () => {
		const model = await parse(7, (index) => (index < 6 ? [claims(4000, 4000, index)] : []));
		expect(model.pages[0]!.shapes.map(({ image }) => !!image)).toEqual([
			true,
			true,
			true,
			true,
			false,
			false,
			true,
		]);
		expect(notices(model)).toContain('emf-picture-budget');
		expect(() => assertViewableDocument(model)).not.toThrow();
		const [first, , , , fifth] = model.pages[0]!.shapes;
		const extra = await parse(1, () => [claims(4000, 4000, 99)]);
		fifth!.image = { ...first!.image!, bytes: extra.pages[0]!.shapes[0]!.image!.bytes };
		expect(() => assertViewableDocument(model)).toThrow('aggregate decoded image limits');
	});
	it('are read by the signature of the file, not by its declared type', () => {
		const bytes = (...parts: (number | string)[]) => {
			const data = parts.flatMap((part) =>
				typeof part === 'string' ? [...part].map((c) => c.charCodeAt(0)) : [part],
			);
			return new Uint8Array(Math.max(40, data.length)).map((_, at) => data[at] ?? 0);
		};
		const jpeg = [0xff, 0xd8, 0xff, 0xe0, 0, 4, 1, 1, 0, 0xff, 0xff, 0xc2, 0, 17, 8, 2, 0, 1, 0];
		expect(rasterPixels(bytes(...jpeg))).toBe(512 * 256);
		expect(rasterPixels(bytes('GIF89a', 0, 2, 0, 1))).toBe(512 * 256);
		expect(rasterPixels(bytes('BM', ...Array<number>(12).fill(0), 12, 0, 0, 0, 5, 0, 4, 0))).toBe(
			20,
		);
		const extended = bytes('RIFF', 0, 0, 0, 0, 'WEBPVP8X', 0, 0, 0, 0, 0, 0, 0, 0, 9, 0, 0, 4);
		expect(rasterPixels(extended)).toBe(50);
		expect(rasterPixels(bytes('\0\0\0 ftypavif'))).toBe(Infinity);
	});
});
