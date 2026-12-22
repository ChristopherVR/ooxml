/** Draw Table, Eraser, Table Size and Table Effects as they are saved and read back. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { TablePptxElement } from '../../index';
import { PptxHandler } from '../../index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { drawTableStroke, eraseTableStroke } from '../../editor/render/table-draw';
import type { TableDrawGrid } from '../../editor/render/table-draw';
import { resizeTablePatch } from '../../editor/render/table-size';

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function seed(): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create({ initialSlideCount: 0 });
	data.slides.push(
		createSlide('Blank')
			.addTable({
				rows: [
					{ cells: [{ text: 'A' }, { text: 'B' }] },
					{ cells: [{ text: 'C' }, { text: 'D' }] },
				],
			})
			.build(),
	);
	return handler.save(data.slides);
}

const tableIn = (elements: readonly { type: string }[] | undefined) => {
	const found = elements?.find((element) => element.type === 'table');
	if (!found) throw new Error('no table');
	return found as TablePptxElement;
};

/** Load, edit the table, save; the reopened table and the saved slide XML. */
async function edit(change: (table: TablePptxElement) => TablePptxElement, from?: Uint8Array) {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(from ?? (await seed())));
	const slide = data.slides[0]!;
	const before = tableIn(slide.elements);
	slide.elements = slide.elements.map((element) => (element === before ? change(before) : element));
	slide.isDirty = true;
	const bytes = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');
	const reopened = await new PptxHandler().load(buffer(bytes));
	return { before, table: tableIn(reopened.slides[0]!.elements), xml, bytes };
}

const gridOf = (table: TablePptxElement): TableDrawGrid => {
	const lines = (shares: number[]) =>
		shares.reduce<number[]>((all, share) => [...all, all.at(-1)! + share], [0]);
	const rows = table.tableData!.rows;
	return {
		columns: lines([...table.tableData!.columnWidths]),
		rows: lines(rows.map(() => 1 / rows.length)),
		snapX: 0.01,
		snapY: 0.01,
	};
};
const PEN = { width: 96 / 72, color: '#ff0000', dash: 'solid' };
const gridWidths = (xml: string) =>
	[...xml.matchAll(/<a:gridCol\b[^>]*\bw="(\d+)"/gu)].map(([, w]) => Number(w));

describe('table drawing round trip', () => {
	it('keeps the runs and paragraphs of both cells when the eraser merges them', async () => {
		const zip = await JSZip.loadAsync(await seed());
		const path = 'ppt/slides/slide1.xml';
		const body = (xml: string) => `<a:txBody><a:bodyPr/><a:lstStyle/>${xml}</a:txBody>`;
		const cells = [
			'<a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" b="1"/><a:t>Bold</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> plain</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>Second</a:t></a:r></a:p>',
			'<a:p><a:r><a:rPr lang="de-DE" i="1"/><a:t>Kursiv</a:t></a:r></a:p>',
		];
		let index = 0;
		const rich = (await zip.file(path)!.async('string')).replace(
			/<a:txBody>[\s\S]*?<\/a:txBody>/gu,
			(old) => (index < 2 ? body(cells[index++]!) : old),
		);
		zip.file(path, rich);
		const { table, xml } = await edit(
			(loaded) => eraseTableStroke(loaded, { x0: 0.5, y0: 0, x1: 0.5, y1: 0.5 }, gridOf(loaded)),
			await zip.generateAsync({ type: 'uint8array' }),
		);
		expect(table.tableData!.rows[0]!.cells[0]).toMatchObject({
			text: 'Bold plain\nSecond\nKursiv',
			gridSpan: 2,
		});
		expect(xml).not.toMatch(/<a:t>[^<]*\n/u);
		const first = /<a:tc\b[\s\S]*?<\/a:tc>/u.exec(xml)![0];
		expect(first.match(/<a:p>/gu)).toHaveLength(3);
		expect(first).toMatch(/algn="r"/u);
		expect(first).toMatch(/b="1"[^>]*>(?:<\/a:rPr>)?<a:t>Bold<\/a:t>/u);
		expect(first).toMatch(/lang="de-DE"/u);
		expect(first).toMatch(/i="1"/u);
	});

	it('saves a cell split by a drawn line and merges it back with the eraser', async () => {
		const drawn = await edit((table) =>
			drawTableStroke(table, { x0: 0.25, y0: 0, x1: 0.25, y1: 0.5 }, gridOf(table), PEN),
		);
		expect(gridWidths(drawn.xml)).toHaveLength(3);
		const data = drawn.table.tableData!;
		expect(data.columnWidths[0]).toBeCloseTo(0.25, 3);
		expect(data.rows[0]!.cells[0]).toMatchObject({
			text: 'A',
			style: { borderRightColor: '#FF0000' },
		});
		expect(data.rows[1]!.cells[0]).toMatchObject({ text: 'C', gridSpan: 2 });
		expect(drawn.table.width).toBeCloseTo(drawn.before.width, 1);

		const erased = await edit(
			(table) => eraseTableStroke(table, { x0: 0.25, y0: 0, x1: 0.25, y1: 0.5 }, gridOf(table)),
			drawn.bytes,
		);
		expect(erased.table.tableData!.rows[0]!.cells[0]).toMatchObject({ text: 'A', gridSpan: 2 });
	});
});

describe('table size round trip', () => {
	it('writes the new width to the grid and the new height to the rows', async () => {
		const sized = await edit((table) => {
			const wide = { ...table, ...resizeTablePatch(table, 'width', table.width * 1.5) };
			return { ...wide, ...resizeTablePatch(wide, 'height', wide.height * 2) };
		});
		const total = gridWidths(sized.xml).reduce((sum, width) => sum + width, 0);
		expect(total / 9525).toBeCloseTo(sized.before.width * 1.5, 0);
		expect(sized.table.width).toBeCloseTo(sized.before.width * 1.5, 1);
		const heights = [...sized.xml.matchAll(/<a:tr\b[^>]*\bh="(\d+)"/gu)].map(([, h]) => Number(h));
		expect(heights.reduce((sum, h) => sum + h, 0) / 9525).toBeCloseTo(sized.before.height * 2, 0);
	});

	it('keeps the ratio of a table with a locked aspect', async () => {
		const sized = await edit((table) => {
			const locked = { ...table, locks: { ...table.locks, noChangeAspect: true } };
			return { ...locked, ...resizeTablePatch(locked, 'width', table.width / 2) };
		});
		expect(sized.table.height).toBeCloseTo(sized.before.height / 2, 1);
		expect(sized.table.locks?.noChangeAspect).toBe(true);
	});

	it('refuses a size outside the limits', async () => {
		const { table } = await edit((element) => element);
		for (const value of [0, -4, Number.NaN, Number.POSITIVE_INFINITY, 1e7]) {
			expect(resizeTablePatch(table, 'height', value)).toBeUndefined();
		}
		expect(
			resizeTablePatch({ ...table, locks: { noResize: true } } as TablePptxElement, 'width', 300),
		).toBeUndefined();
	});
});

describe('table effects round trip', () => {
	it('writes the effect list before the style id, and an empty one for none', async () => {
		const shadow = await edit((table) => ({
			...table,
			tableData: {
				...table.tableData!,
				tableEffects: [
					{ kind: 'outerShdw', xml: { '@_dist': '38100', 'a:prstClr': { '@_val': 'black' } } },
				],
			},
		}));
		expect(shadow.xml).toMatch(
			/<a:tblPr[^>]*><a:effectLst><a:outerShdw[\s\S]*<\/a:effectLst><a:tableStyleId>/u,
		);
		expect(shadow.table.tableData!.tableEffects).toHaveLength(1);
		const none = await edit(
			(table) => ({ ...table, tableData: { ...table.tableData!, tableEffects: [] } }),
			shadow.bytes,
		);
		expect(none.xml).toMatch(/<a:effectLst\s*(?:\/>|><\/a:effectLst>)<a:tableStyleId>/u);
		expect(none.table.tableData!.tableEffects).toEqual([]);
	});

	it('writes, keeps and removes a cell bevel', async () => {
		const restyle =
			(cell3D: { bevelPreset: string } | undefined) =>
			(table: TablePptxElement): TablePptxElement => ({
				...table,
				tableData: {
					...table.tableData!,
					rows: table.tableData!.rows.map((row) => ({
						...row,
						cells: row.cells.map((cell) => {
							const style = { ...cell.style };
							if (cell3D) style.cell3D = cell3D;
							else delete style.cell3D;
							return { ...cell, style };
						}),
					})),
				},
			});
		const bevelled = await edit(restyle({ bevelPreset: 'cross' }));
		expect(bevelled.xml).toMatch(
			/<a:cell3D><a:bevel prst="cross"\s*(?:\/>|><\/a:bevel>)<\/a:cell3D>/u,
		);
		expect(bevelled.table.tableData!.rows[0]!.cells[0]!.style?.cell3D).toEqual({
			bevelPreset: 'cross',
		});
		const kept = await edit((table) => ({ ...table }), bevelled.bytes);
		expect(kept.xml).toContain('prst="cross"');
		const flat = await edit(restyle(undefined), bevelled.bytes);
		expect(flat.xml).not.toContain('cell3D');
	});
});
