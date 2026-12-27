import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { emf, polygon16, record } from './emf-admission.test-fixtures';
import { playedMetafile } from './metafile-played';
import { metafileDrawing } from './metafile-work';
import {
	plus,
	plusBrush,
	plusObject,
	plusPath,
	plusRecord,
	tangle,
	windowsMetafile,
	wmfCarrying,
	wmfRecord,
} from './metafile-test-fixtures';

const polygon = (points: number) => polygon16(tangle(points));
const clip = record(67, [1]);
const path = (...figures: Uint8Array[]) => [record(59), ...figures, record(60)];
const zeros = (count: number) => Array<number>(count).fill(0);
/** A gradient from the centre to `points` colours around it. */
const gradientBrush = (points: number) =>
	plusBrush([3, 0, 0, 0xffff0000, 0, 0, points, ...zeros(points), points, ...zeros(points * 2)]);
const LARGEST = 2048;

describe('how a metafile can be drawn in reasonable time', () => {
	it.each([
		['a plain polygon of 60,000 points', emf([polygon(60_000)])],
		['an EMF+ fill of 16,000 points', emf([plus(plusObject(3, plusPath(16_000)))])],
		['a dashed line of 7,000 points', emf([record(38, [1, 1, 1, 0, 0]), polygon(7000)])],
		['a hatched polygon of 1,500 points', emf([record(39, [1, 2, 0, 3]), polygon(1500)])],
		['a clip path of 1,500 points', emf([...path(polygon(1500)), clip])],
		['a filled path of 8,000 points', emf([...path(polygon(8000)), record(62, zeros(4))])],
		[
			'two paths of 1,500 points',
			emf([...path(polygon(1500)), clip, ...path(polygon(1500)), clip]),
		],
		['a gradient of two triangles', emf([record(118, [0, 0, 9, 9, 4, 2, 2, ...zeros(20)])])],
		['a Windows metafile', windowsMetafile(wmfRecord(0x0324, [2000, ...zeros(4000)]))],
	])('draws %s at full size', (_name, bytes) => {
		expect(metafileDrawing(bytes)?.side).toBe(LARGEST);
	});

	it.each([
		['a plain polygon of 70,000 points', emf([polygon(70_000)])],
		['a dashed line of 9,000 points', emf([record(38, [1, 1, 1, 0, 0]), polygon(9000)])],
		['a hatched polygon', emf([record(39, [1, 2, 0, 3]), polygon(2500)])],
		['a polygon with a pattern', emf([record(94, zeros(8)), polygon(2500)])],
		['a polygon with a raster operation', emf([record(20, [7]), polygon(2500)])],
		['a clip path', emf([...path(polygon(2500)), clip])],
		['a clip path of many figures', emf([...path(...Array(9).fill(polygon(300))), clip])],
		['a gradient of many triangles', emf([record(118, [0, 0, 9, 9, 99, 65, 2, ...zeros(200)])])],
		['a path gradient of many points', emf([plus(gradientBrush(100))])],
		['an EMF+ hatch', emf([plus(plusBrush([1, 5, 0, 0]), plusObject(3, plusPath(2500)))])],
		['an EMF+ brush without its version', emf([plus(plusRecord(0x4008, 0x0101, [0, 1, 5, 0, 0]))])],
		[
			'a Windows metafile with a hatch',
			windowsMetafile(wmfRecord(0x02fc, [2, 0, 0, 3]), wmfRecord(0x0324, [2500, ...zeros(5000)])),
		],
	])('does not draw %s', (_name, bytes) => {
		expect(metafileDrawing(bytes)).toBeUndefined();
	});

	it('paints a path gradient of some points at a lower resolution', () => {
		expect(metafileDrawing(emf([plus(gradientBrush(4))]))!.side).toBe(LARGEST);
		expect(metafileDrawing(emf([plus(gradientBrush(20))]))!.side).toBe(1000);
	});

	it('works out raster operations exactly only when they are few for the size', () => {
		const xor = (count: number) =>
			metafileDrawing(emf([record(20, [7]), ...Array(count).fill(record(43, zeros(4)))]))!;
		expect(xor(20).exactRaster(1_000_000)).toBe(true);
		expect(xor(20).exactRaster(2_000_000)).toBe(false);
		expect(xor(2000).exactRaster(100_000)).toBe(false);
		expect(metafileDrawing(emf([record(43, zeros(4))]))!.exactRaster(4_000_000)).toBe(true);
	});

	it('looks at an EMF+ object split over records and comments', () => {
		const words = plusPath(70_000);
		const half = words.length >> 1;
		const part = (mark: number, data: number[]) =>
			plus(plusRecord(0x4008, mark | 0x0301, [words.length * 4, ...data]));
		const split = [part(0x8000, words.slice(0, half)), part(0, words.slice(half))];
		expect(metafileDrawing(emf(split))).toBeUndefined();
		const small = plusPath(100);
		const whole = plus(plusRecord(0x4008, 0x8301, [small.length * 4, ...small]));
		expect(metafileDrawing(emf([whole]))).toBeDefined();
	});

	it('takes a metafile inside a picture as one figure', () => {
		const inside = (...records: Uint8Array[]) => {
			const nested = emf(records);
			const words = [...new Uint32Array(nested.slice().buffer)];
			return emf([plus(plusObject(5, [2, 1, nested.length, ...words]))]);
		};
		expect(metafileDrawing(inside(polygon(1000), polygon(1000)))).toBeDefined();
		expect(metafileDrawing(inside(...Array(40).fill(polygon(2000))))).toBeUndefined();
		expect(metafileDrawing(inside(record(20, [7]), polygon(4)))).toBeUndefined();
	});

	it('refuses a picture file of too many pixels inside a metafile', () => {
		const png = encodePng(1, 1, new Uint8Array(3));
		const bytes = new Uint8Array(Math.ceil(png.length / 4) * 4);
		bytes.set(png);
		new DataView(bytes.buffer).setUint32(16, 30_000);
		new DataView(bytes.buffer).setUint32(20, 30_000);
		const words = [...new Uint32Array(bytes.buffer)];
		expect(
			metafileDrawing(emf([plus(plusObject(5, [1, 0, 0, 0, 0, 0, ...words]))])),
		).toBeUndefined();
		const dib = [40, 9, 9, 1 | (24 << 16), 5, 0, 0, 0, 0, 0];
		const stretch = record(81, [
			...zeros(10),
			80,
			40,
			120,
			bytes.length,
			...zeros(4),
			...dib,
			...words,
		]);
		expect(metafileDrawing(emf([stretch]))).toBeUndefined();
	});
});

describe('the metafile Windows plays', () => {
	const inner = emf([...path(polygon(2500)), clip]);

	it('is the enhanced metafile a Windows metafile carries', () => {
		expect(playedMetafile(wmfCarrying(inner))).toEqual(inner);
		expect(playedMetafile(wmfCarrying(inner, { placeable: true }))).toEqual(inner);
		expect(metafileDrawing(playedMetafile(wmfCarrying(inner)))).toBeUndefined();
	});
	it('is the Windows metafile itself when that copy is damaged', () => {
		const damaged = wmfCarrying(inner, { missing: 1 });
		expect(playedMetafile(damaged)).toBe(damaged);
	});
});
