import { convertMetafileToSvgTree } from 'emf-converter';
import { describe, expect, it, vi } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { emf, polygon16, record } from './emf-admission.test-fixtures';
import { VISIO_METAFILE_PAGE_BYTES } from './metafile-drawing';
import { metafileDrawing as drawing } from './metafile-test-fixtures';
import { parseVsdx, type VisioDocumentCache } from './index';
import { assertViewableDocument } from './ui/scene-validation';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;
const text = record(22, [0]);
const triangle = polygon16([
	[0, 0],
	[90, 0],
	[0, 90],
]);
/** A metafile whose frame is 2,100 by 1,500 pixels, as large as Visio saves for a screenshot. */
function large(index: number): Uint8Array {
	const bytes = emf([text, record(39, [1, 0, index, 0]), triangle]);
	const view = new DataView(bytes.buffer);
	const perPixel = (at: number) =>
		(100 * view.getInt32(80 + at, true)) / view.getInt32(72 + at, true);
	view.setInt32(16, 2099, true);
	view.setInt32(20, 1499, true);
	view.setInt32(32, 2100 * perPixel(0), true);
	view.setInt32(36, 1500 * perPixel(4), true);
	return bytes;
}
const shown = (model: Awaited<ReturnType<typeof parseVsdx>>) =>
	model.pages[0]!.shapes.filter((item) => item.image).length;
const notices = (model: Awaited<ReturnType<typeof parseVsdx>>) =>
	model.diagnostics.map(({ code }) => code).filter((code) => code.startsWith('emf-'));

describe('metafiles that Visio saves', () => {
	it('opens a drawing with 24 large ones', async () => {
		const files = Array.from({ length: 24 }, (_, index) => large(index));
		const model = await parseVsdx(await drawing(files), { metafileConverter });
		expect(shown(model)).toBe(24);
		const { pixelWidth, pixelHeight } = model.pages[0]!.shapes[0]!.image!;
		// As many pixels as these would be refused as bitmaps.
		expect(24 * pixelWidth * pixelHeight).toBeGreaterThan(64_000_000);
		expect(() => assertViewableDocument(model)).not.toThrow();
	});
	it('opens a drawing with a large one placed 90 times', async () => {
		const input = await drawing([large(0)], Array<number>(90).fill(0));
		const model = await parseVsdx(input, { metafileConverter });
		expect(shown(model)).toBe(90);
		expect(() => assertViewableDocument(model)).not.toThrow();
	});
	it('leaves out what a page cannot draw in time, and says so', async () => {
		const side = 'M0 0'.repeat(1_000_000);
		const converter = async () => ({
			tag: 'svg',
			attrs: { width: 4, height: 4 },
			children: [{ tag: 'path', attrs: { d: side } }],
		});
		const input = await drawing([large(0)], Array<number>(20).fill(0));
		const model = await parseVsdx(input, { metafileConverter: converter });
		const { image } = model.pages[0]!.shapes[0]!;
		const fits = Math.floor(VISIO_METAFILE_PAGE_BYTES / image!.bytes.length);
		expect(shown(model)).toBe(fits);
		expect(notices(model).filter((code) => code === 'emf-page-limit')).toHaveLength(20 - fits);
		expect(() => assertViewableDocument(model)).not.toThrow();
		model.pages[0]!.shapes.at(-1)!.image = image!;
		expect(() => assertViewableDocument(model)).toThrow('The scene exceeds safe metafile limits.');
	});
});

describe('a metafile that takes too long', () => {
	it('takes neither the time of the others nor of the drawing', async () => {
		const now = vi.spyOn(Date, 'now');
		let clock = 1_000_000;
		now.mockImplementation(() => clock);
		const timeouts: (number | undefined)[] = [];
		const converter: VisioMetafileTreeConverter = async (_bytes, { timeoutMs }) => {
			timeouts.push(timeoutMs);
			clock += timeoutMs! + 100;
			throw new DOMException('The operation was aborted due to timeout', 'TimeoutError');
		};
		try {
			const input = await drawing([0, 1, 2, 3].map(large));
			const model = await parseVsdx(input, { metafileConverter: converter });
			expect(timeouts).toEqual([100, 100, 100, 100, 2000, 2000, 2000, 1900]);
			expect(notices(model)).toEqual([
				'emf-picture-time',
				'emf-picture-time',
				'emf-picture-time',
				'emf-picture-time',
			]);
		} finally {
			now.mockRestore();
		}
	});
	it('does not count the time the converter takes to load', async () => {
		const now = vi.spyOn(Date, 'now');
		let clock = 1_000_000;
		now.mockImplementation(() => clock);
		let loaded = false;
		const converter: VisioMetafileTreeConverter = Object.assign(
			(...args: Parameters<VisioMetafileTreeConverter>) => metafileConverter(...args),
			{
				load: async () => {
					if (!loaded) clock += 5000;
					loaded = true;
				},
			},
		);
		try {
			const input = await drawing([0, 1].map(large));
			expect(shown(await parseVsdx(input, { metafileConverter: converter }))).toBe(2);
		} finally {
			now.mockRestore();
		}
	});
	it('says when the converter could not be loaded', async () => {
		const converter = Object.assign(vi.fn(), { load: () => Promise.reject(new Error('offline')) });
		const model = await parseVsdx(await drawing([large(0)]), { metafileConverter: converter });
		expect(notices(model)).toEqual(['emf-picture-converter']);
		expect(converter).not.toHaveBeenCalled();
	});
});

it('converts a metafile once for a drawing that is read again', async () => {
	const converter = vi.fn(metafileConverter);
	const documentCache: VisioDocumentCache = {};
	const read = async (files: Uint8Array[]) =>
		parseVsdx(await drawing(files), { metafileConverter: converter, documentCache });
	const first = await read([large(0), large(1)]);
	const again = await read([large(0), large(1)]);
	expect(converter).toHaveBeenCalledTimes(2);
	expect(again.pages).toEqual(first.pages);
	expect(notices(again)).toEqual(notices(first));
	await read([large(0), large(2)]);
	expect(converter).toHaveBeenCalledTimes(3);
	// Only the pictures of the last read are kept.
	await read([large(0), large(1)]);
	expect(converter).toHaveBeenCalledTimes(4);
});
