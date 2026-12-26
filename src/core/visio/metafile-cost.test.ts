import { convertMetafile } from 'emf-converter';
import { describe, expect, it } from 'vitest';
import { METAFILE_PICTURE_OPTIONS } from '../drawingml/metafile-picture';
import { encodePng } from '../drawingml/raster-encode';
import { WMF } from '../email/test-support/metafiles';
import { emf, polygon16, record } from './emf-admission.test-fixtures';
import { isCheapMetafile } from './metafile-cost';

/** Points that cross each other everywhere, the slowest figure to fill. */
const tangle = (count: number): [number, number][] => {
	let seed = 7;
	const next = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % 100;
	return Array.from({ length: count }, () => [next(), next()]);
};
const plus = (...records: number[][]) => {
	const words = [0x2b464d45, ...records.flat()];
	return record(70, [words.length * 4, ...words]);
};
/** An EMF+ record of `type` whose data is `words`. */
const plusRecord = (type: number, flags: number, words: number[]) => [
	(flags << 16) | type,
	12 + words.length * 4,
	words.length * 4,
	...words,
];
/** The header of an EMF+ bitmap, then a PNG of 30,000 pixels a side. */
const hugePng = (() => {
	const png = encodePng(1, 1, new Uint8Array(3));
	const bytes = new Uint8Array(28 + Math.ceil(png.length / 4) * 4);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 0xdbc01002, true);
	view.setUint32(4, 1, true);
	bytes.set(png, 28);
	view.setUint32(28 + 16, 30_000);
	view.setUint32(28 + 20, 30_000);
	return [...new Uint32Array(bytes.buffer)];
})();
const zeros = (count: number) => Array<number>(count).fill(0);
const wmfRecord = (type: number, words: number) => {
	const bytes = new Uint8Array(18 + 6 + words * 2);
	bytes.set(WMF.subarray(WMF[0] === 0xd7 ? 22 : 0, WMF[0] === 0xd7 ? 40 : 18));
	const view = new DataView(bytes.buffer);
	view.setUint32(18, 3 + words, true);
	view.setUint16(22, type, true);
	return bytes;
};

describe('the cost of a metafile preview', () => {
	it.each([
		['an ordinary WMF', WMF],
		['an ordinary polygon', emf([polygon16(tangle(100))])],
		['many small polygons', emf(Array.from({ length: 500 }, () => polygon16(tangle(30))))],
		['a large bitmap', emf([record(81, zeros(20_000))])],
		[
			'a large EMF+ bitmap',
			emf([plus(plusRecord(0x4008, 0x0500, [0xdbc01002, 1, ...zeros(9000)]))]),
		],
		['a large WMF bitmap', wmfRecord(0x0f43, 20_000)],
		[
			'separate paths',
			emf(
				[59, 60, 59, 60]
					.map((type) => record(type))
					.flatMap((path) => [path, polygon16(tangle(3000))]),
			),
		],
	])('accepts %s', (_name, bytes) => {
		expect(isCheapMetafile(bytes)).toBe(true);
	});

	it.each([
		['a polygon of very many points', emf([polygon16(tangle(16_000))])],
		[
			'a path built of many records',
			emf([record(59), ...Array.from({ length: 40 }, () => polygon16(tangle(400)))]),
		],
		['an EMF+ figure of very many points', emf([plus(plusRecord(0x400c, 0, zeros(9000)))])],
		['an EMF+ path in several records', emf([plus(plusRecord(0x4008, 0x8300, zeros(900)))])],
		[
			'a metafile inside an EMF+ picture',
			emf([plus(plusRecord(0x4008, 0x0500, [0xdbc01002, 2, 3, 0, 0, 0, 0, 0]))]),
		],
		['an EMF+ picture of very many pixels', emf([plus(plusRecord(0x4008, 0x0500, hugePng))])],
		['a WMF polygon of very many points', wmfRecord(0x0324, 20_000)],
	])('refuses %s', (_name, bytes) => {
		expect(isCheapMetafile(bytes)).toBe(false);
	});

	it('lets nothing through that outlasts the time of a drawing', async () => {
		const bytes = emf([
			record(59),
			polygon16(tangle(4000)),
			record(60),
			record(63, [0, 0, 99, 99]),
		]);
		expect(isCheapMetafile(bytes)).toBe(true);
		const start = performance.now();
		await convertMetafile(bytes, {
			...METAFILE_PICTURE_OPTIONS,
			dpiScale: 3,
			timeoutMs: 4000,
			format: 'png',
		}).catch(() => undefined);
		expect(performance.now() - start).toBeLessThan(10_000);
	}, 30_000);
});
