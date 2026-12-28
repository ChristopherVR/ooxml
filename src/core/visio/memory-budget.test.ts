import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createVsdx } from './create-document';
import { editVsdx, parseVsdx } from './index';
import { editMaxCells, editSizeRefusal, FormulaHeap } from './memory-budget';

const MiB = 1024 * 1024;

/** A page of `count` labelled rectangles in a row, each with its own outline. */
async function drawing(count: number): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await createVsdx({ width: 34, height: 22 }));
	const shapes = Array.from(
		{ length: count },
		(_, i) =>
			`<Shape ID="${i + 1}" Type="Shape"><Cell N="PinX" V="${(i % 100) * 0.3 + 0.2}"/><Cell N="PinY" V="${Math.floor(i / 100) * 0.3 + 0.2}"/><Cell N="Width" V="0.2"/><Cell N="Height" V="0.2"/><Cell N="LocPinX" V="0.1" F="Width*0.5"/><Cell N="LocPinY" V="0.1" F="Height*0.5"/><Section N="Geometry" IX="0"><Row T="MoveTo" IX="1"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row><Row T="LineTo" IX="2"><Cell N="X" V="0.2"/><Cell N="Y" V="0"/></Row><Row T="LineTo" IX="3"><Cell N="X" V="0.2"/><Cell N="Y" V="0.2"/></Row><Row T="LineTo" IX="4"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row></Section><Text>S${i + 1}</Text></Shape>`,
	);
	zip.file(
		'visio/pages/page1.xml',
		`<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main" xml:space="preserve"><Shapes>${shapes.join('')}</Shapes></PageContents>`,
	);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

describe('memory budget of a read or an edit', () => {
	// 370 shapes cost about 9 MiB of XML and 1 MiB of model: a read fits 12 MiB, an edit does not.
	const limits = { maxXmlHeapBytes: 12 * MiB };

	it('opens a drawing within the budget and says when an edit of it would not fit', async () => {
		const document = await parseVsdx(await drawing(370), { limits });
		expect(document.pages[0]!.shapes).toHaveLength(370);
		expect(document.diagnostics).toContainEqual(
			expect.objectContaining({
				code: 'edit-size-limit',
				severity: 'info',
				message:
					'This drawing is too large to edit here: an edit would need more than 12 MB of memory.',
			}),
		);
		const roomy = await parseVsdx(await drawing(370), { limits: { maxXmlHeapBytes: 64 * MiB } });
		expect(roomy.diagnostics.some((item) => item.code === 'edit-size-limit')).toBe(false);
	});

	it('says so by the budget of the edits where a read has more', async () => {
		const read = { maxXmlHeapBytes: 64 * MiB };
		const codes = async (editXmlHeapBytes: number) =>
			(await parseVsdx(await drawing(370), { limits: read, editXmlHeapBytes })).diagnostics.map(
				(item) => item.code,
			);
		expect(await codes(12 * MiB)).toContain('edit-size-limit');
		expect(await codes(64 * MiB)).not.toContain('edit-size-limit');
	});

	it('charges every package an edit opens to one budget', async () => {
		// Each package alone fits; the edit's copy of what it reads and its re-read of the result do not.
		const bytes = await drawing(370);
		await expect(
			editVsdx(bytes, [{ type: 'rename-page', pageId: '0', name: 'Renamed' }], { limits }),
		).rejects.toMatchObject({
			code: 'LIMIT_XML_MEMORY',
			message:
				'This drawing would need more than 12 MB of memory to edit, more than this viewer allows.',
		});
		const edited = await editVsdx(bytes, [{ type: 'rename-page', pageId: '0', name: 'Renamed' }], {
			limits: { maxXmlHeapBytes: 64 * MiB },
		});
		expect((await parseVsdx(edited.bytes)).pages[0]!.name).toBe('Renamed');
	});

	it('charges the model a read builds, not only its XML', async () => {
		// The page's XML costs about 1.68 MiB and the model of its 60 shapes 0.2 MiB more.
		const bytes = await drawing(60);
		await expect(
			parseVsdx(bytes, { limits: { maxXmlHeapBytes: 1.8 * MiB } }),
		).rejects.toMatchObject({
			code: 'LIMIT_XML_MEMORY',
			message:
				'This drawing would need more than 2 MB of memory to open, more than this viewer allows.',
		});
		await expect(parseVsdx(bytes, { limits: { maxXmlHeapBytes: 2 * MiB } })).resolves.toBeDefined();
	});

	it('charges an edit that works on the parsed page once, and one that copies it twice', async () => {
		// 370 shapes cost about 9 MiB: one copy fits 16 MiB, the page and a copy of it do not.
		const bytes = await drawing(370);
		const limits = { maxXmlHeapBytes: 16 * MiB };
		const { diagnostics } = await parseVsdx(bytes, { limits });
		expect(diagnostics.some((item) => item.code === 'edit-size-limit')).toBe(false);
		const target = { pageId: '0', shapeId: '7' };
		for (const edit of [
			{ ...target, type: 'move-shape', x: 3, y: 4 },
			{ ...target, type: 'replace-plain-text', text: 'Edited' },
			{ ...target, type: 'format-shape', fillColor: '#ff0000' },
			{ ...target, type: 'delete-shape' },
		] as const) {
			const result = await editVsdx(bytes, [edit], { limits });
			expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
		}
		const reorder = { ...target, type: 'reorder-shape', order: 'front' } as const;
		await expect(editVsdx(bytes, [reorder], { limits })).rejects.toMatchObject({
			code: 'LIMIT_XML_MEMORY',
		});
		const roomy = { maxXmlHeapBytes: 32 * MiB };
		await expect(editVsdx(bytes, [reorder], { limits: roomy })).resolves.toBeDefined();
	});

	it('follows as many cells in an edit as its memory budget has room for', () => {
		expect(editMaxCells(64 * MiB)).toBe(100_000);
		expect(editMaxCells(480 * MiB)).toBe(419_430);
		expect(editMaxCells(2048 * MiB)).toBe(1_789_569);
	});

	it('says a drawing is too large for the memory or the time of an edit', () => {
		// The largest drawing a web worker edits: 320 MiB of XML and 400,000 cells in ten seconds.
		expect(editSizeRefusal(320 * MiB, 400_000, 480 * MiB)).toBeUndefined();
		expect(editSizeRefusal(321 * MiB, 1, 480 * MiB)).toMatch(/more than 480 MB of memory/);
		expect(editSizeRefusal(1, 400_001, 480 * MiB)).toMatch(/more than the 400000 an edit/);
		// A host that gives an edit more time and memory may follow more.
		expect(editSizeRefusal(1, 1_000_000, 2048 * MiB)).toMatch(/400000/);
		expect(editSizeRefusal(1, 1_000_000, 2048 * MiB, 60_000)).toBeUndefined();
		// Beyond 2.4 GiB the memory alone allows more, as it did before edits were bound by time.
		expect(editSizeRefusal(1, 671_088, 4096 * MiB)).toBeUndefined();
		expect(editSizeRefusal(1, 671_089, 4096 * MiB)).toMatch(/more than the 671088 an edit/);
	});

	it('counts the parsed form of each different formula, and what every cell reads', () => {
		const heap = (...formulas: string[]) => {
			const counted = new FormulaHeap();
			for (const formula of formulas) counted.add(formula);
			return counted.used;
		};
		const long = (first: number) => `${first}${'+1'.repeat(240)}`;
		// Measured: 80,000 such formulas take about 28 KB each.
		expect(heap(long(1))).toBeGreaterThan(28_000);
		expect(heap(long(1), long(2))).toBe(2 * heap(long(1)));
		// An equal formula shares the parsed form, not the cells it reads.
		expect(heap(long(1), long(1)) - heap(long(1))).toBeLessThan(500);
		expect(heap('Width*0.5', 'Width*0.5')).toBeGreaterThan(heap('Width*0.5') + 300);
		// A formula too long to parse is never kept.
		expect(heap('1'.repeat(8193))).toBe(0);
	});

	it('says a drawing is too large for its formulas', () => {
		expect(editSizeRefusal(100 * MiB, 1, 480 * MiB, undefined, 380 * MiB)).toBeUndefined();
		expect(editSizeRefusal(100 * MiB, 1, 480 * MiB, undefined, 381 * MiB)).toBe(
			'This drawing is too large to edit here: an edit would need more than 480 MB of memory.',
		);
	});

	it('edits a page of more than 100,000 cells in the memory of a web worker', async () => {
		const bytes = await drawing(4_600);
		// 4,600 shapes are 101,200 cells: more than an edit followed before.
		const limits = { maxRuntimeMs: 120_000, maxXmlHeapBytes: 480 * MiB };
		const document = await parseVsdx(bytes, { limits });
		expect(document.diagnostics.some((item) => item.code === 'edit-size-limit')).toBe(false);
		const edited = await editVsdx(
			bytes,
			[{ type: 'replace-plain-text', pageId: '0', shapeId: '7', text: 'Edited' }],
			{ limits },
		);
		expect((await parseVsdx(edited.bytes, { limits })).pages[0]!.shapes[6]!.text?.plainText).toBe(
			'Edited',
		);
	}, 120_000);
});
