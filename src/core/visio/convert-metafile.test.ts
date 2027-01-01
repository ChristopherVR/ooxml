import { convertMetafileToSvgTree } from 'emf-converter';
import { describe, expect, it, vi } from 'vitest';
import { convertVisioMetafile, type VisioMetafileTreeConverter } from './convert-metafile';
import { emf, record, setWord } from './emf-admission.test-fixtures';
import { validateVisioForeignVector, type VisioForeignVectorNode } from './foreign-vector';

function pens(items: readonly VisioForeignVectorNode[]): boolean[] {
	return items.flatMap((item) =>
		item.kind === 'group'
			? pens(item.items)
			: item.paint.stroke === 'none'
				? []
				: [!!item.paint.hairline],
	);
}
const tree = () => ({
	tag: 'svg',
	attrs: { xmlns: 'http://www.w3.org/2000/svg', width: 100, height: 100, viewBox: '0 0 100 100' },
	children: [],
});
describe('bounded package conversion adapter', () => {
	it('preserves the selected zero-width pen through clips, fills, restore and handle reuse', async () => {
		const line = (y: number) => [record(27, [0, y]), record(54, [90, y])];
		const select = (id: number) => record(37, [id]);
		const input = emf([
			record(38, [1, 0, 0, 0, 0]),
			record(38, [2, 0, 1, 0, 0]),
			record(38, [3, 5, 0, 0, 0]),
			select(1),
			...line(5),
			record(33),
			record(30, [0, 0, 80, 80]),
			select(3),
			record(43, [10, 10, 20, 20]),
			select(2),
			...line(25),
			select(0x80000008),
			record(43, [10, 30, 20, 40]),
			record(34, [-1]),
			record(43, [10, 50, 20, 60]),
			select(0x80000007),
			...line(65),
			record(40, [1]),
			record(38, [1, 0, 1, 0, 0]),
			select(1),
			...line(75),
		]);
		const before = input.slice();
		const result = await convertVisioMetafile(input, convertMetafileToSvgTree);
		expect(result.status).toBe('ok');
		if (result.status !== 'ok') return;
		expect(input).toEqual(before);
		const copy = validateVisioForeignVector(structuredClone(result.vector));
		expect(pens(copy.items)).toEqual([true, false, true, false, false]);
	});
	it('takes explicit pen widths from the converter and avoids guessing when paths are missing', async () => {
		const input = emf([
			record(38, [1, 0, 0, 0, 0]),
			record(37, [1]),
			record(27, [5, 5]),
			record(54, [50, 5]),
			record(37, [0x80000007]),
			record(54, [50, 40]),
		]);
		const path = (attrs = {}) => ({
			tag: 'path',
			attrs: { d: 'M 5 5 L 50 5', stroke: '#000000', ...attrs },
		});
		const marked = path({ 'vector-effect': 'non-scaling-stroke' });
		for (const [children, expected] of [
			[[path()], [false]],
			[[marked], [true]],
			[
				[path(), marked],
				[false, true],
			],
			[
				[path({ 'stroke-width': 2 }), path()],
				[false, false],
			],
		] as const) {
			const convert = vi.fn<VisioMetafileTreeConverter>(async () => ({ ...tree(), children }));
			const result = await convertVisioMetafile(input, convert);
			expect(convert.mock.calls[0]?.[1].nonScalingHairlines).toBe(true);
			expect(result.status).toBe('ok');
			if (result.status === 'ok') expect(pens(result.vector.items)).toEqual(expected);
		}
	});
	it('copies only the selected input view and passes fixed safe converter options', async () => {
		const source = emf([record(43, [0, 0, 20, 20])]);
		const padded = new Uint8Array(source.length + 8);
		padded.set(source, 4);
		const convert = vi.fn<VisioMetafileTreeConverter>(async (buffer: ArrayBuffer) => {
			expect(new Uint8Array(buffer)).toEqual(source);
			expect(buffer).not.toBe(padded.buffer);
			return tree();
		});
		const result = await convertVisioMetafile(padded.subarray(4, padded.length - 4), convert);
		expect(result.status).toBe('ok');
		expect(convert.mock.calls[0]?.[1]).toMatchObject({
			exactRasterOps: false,
			dpiScale: 1,
			maxCanvasDimension: 2048,
		});
	});
	it.each([
		new Uint8Array(),
		emf([record(0xffff)]),
		emf([record(34, [-1])]),
		new Uint8Array(256 * 1024 + 1),
	])('never calls the package for rejected input', async (bytes) => {
		const convert = vi.fn();
		expect((await convertVisioMetafile(bytes, convert)).status).not.toBe('ok');
		expect(convert).not.toHaveBeenCalled();
	});
	it('rejects shared input and never invokes caller accessors', async () => {
		const bytes = emf([]),
			getter = vi.fn(() => {
				throw new Error('getter');
			});
		Object.defineProperty(bytes, 'byteLength', { get: getter });
		expect((await convertVisioMetafile(bytes, async () => tree())).status).toBe('ok');
		expect(getter).not.toHaveBeenCalled();
		expect(
			(
				await convertVisioMetafile(
					new Uint8Array(new SharedArrayBuffer(128)),
					vi.fn<VisioMetafileTreeConverter>(),
				)
			).status,
		).toBe('invalid');
	});
	it.each([
		null,
		{ ...tree(), attrs: { ...tree().attrs, width: 90, viewBox: '0 0 90 100' } },
		{ ...tree(), children: [{ tag: 'script', attrs: {}, children: [] }] },
	])('rejects null, wrong dimensions and active output', async (output) => {
		expect((await convertVisioMetafile(emf([]), async () => output)).status).toBe(
			'conversion-failed',
		);
	});
	it('places the drawing in the frame the header declares, as Visio does', async () => {
		// The rectangle takes a fifth of a frame of 1000 by 500 pixels. Visio 16 shows it as a fifth of
		// the shape, and not over all of it.
		const bytes = emf([record(43, [200, 100, 400, 300])]);
		const view = new DataView(bytes.buffer);
		[200, 100, 400, 300, 0, 0, 10_000, 5000].forEach((n, i) => view.setInt32(8 + i * 4, n, true));
		const result = await convertVisioMetafile(
			bytes,
			convertMetafileToSvgTree as VisioMetafileTreeConverter,
		);
		expect(result).toMatchObject({ status: 'ok', vector: { width: 1000, height: 500 } });
	});
	it.each([setWord(emf([]), 16, 2048), emf(Array.from({ length: 511 }, () => record(27, [0, 0])))])(
		'rejects excessive dimensions or records before package execution',
		async (bytes) => {
			const convert = vi.fn();
			expect((await convertVisioMetafile(bytes, convert)).status).toBe('budget-exceeded');
			expect(convert).not.toHaveBeenCalled();
		},
	);
	it('reports oversized output as budget exceeded', async () => {
		const output = { ...tree(), children: new Array(25_001).fill(null) };
		expect((await convertVisioMetafile(emf([]), async () => output)).status).toBe(
			'budget-exceeded',
		);
	});
	it('redacts converter errors', async () => {
		const result = await convertVisioMetafile(emf([]), async () => {
			throw new Error('private document contents');
		});
		expect(result.status).toBe('conversion-failed');
		expect(JSON.stringify(result)).not.toContain('private document');
	});
	it('isolates input changes during async package work', async () => {
		const source = emf([]);
		await convertVisioMetafile(source, async (buffer) => {
			const before = new Uint8Array(buffer).slice();
			source.fill(0);
			await Promise.resolve();
			expect(new Uint8Array(buffer)).toEqual(before);
			return tree();
		});
	});
});

it('applies the tighter conversion output ceiling before retaining a document asset', async () => {
	const output = {
		...tree(),
		children: Array.from({ length: 2048 }, () => ({ tag: 'g', attrs: {}, children: [] })),
	};
	const result = await convertVisioMetafile(emf([]), async () => output);
	expect(result).toMatchObject({ status: 'budget-exceeded', code: 'vector-limit' });
});
