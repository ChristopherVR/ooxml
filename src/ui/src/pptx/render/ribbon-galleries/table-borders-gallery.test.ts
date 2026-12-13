import type { PptxElement, PptxTableCellStyle, PptxTableData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import type { RibbonGalleryContext } from './gallery-types';

/** A 4 x 4 table; the tests select the 2 x 2 block in the middle. */
function table(): PptxElement {
	const rows = [0, 1, 2, 3].map((r) => ({
		height: 20,
		cells: [0, 1, 2, 3].map((c) => ({ text: `${r}${c}` })),
	}));
	const data: PptxTableData = { columnWidths: [0.25, 0.25, 0.25, 0.25], rows };
	return {
		id: 't1',
		type: 'table',
		x: 0,
		y: 0,
		width: 400,
		height: 80,
		tableData: data,
	} as unknown as PptxElement;
}

const MIDDLE = [
	{ row: 1, column: 1 },
	{ row: 1, column: 2 },
	{ row: 2, column: 1 },
	{ row: 2, column: 2 },
];

function apply(item: string, ctx: RibbonGalleryContext): PptxTableData {
	const result = applyRibbonGalleryItem('tableBorders', item, ctx);
	if (result?.kind !== 'element') throw new Error('expected an element result');
	return (result.patch as { tableData: PptxTableData }).tableData;
}

const style = (data: PptxTableData, r: number, c: number): PptxTableCellStyle =>
	data.rows[r]?.cells[c]?.style ?? {};

const PEN = 96 / 72;

describe('Table Design > Borders', () => {
	it('lists the twelve PowerPoint border choices', () => {
		const gallery = buildRibbonGallery('tableBorders', { element: table() });
		expect(gallery.disabled).toBe(false);
		expect(gallery.sections[0]?.items.map((item) => item.id)).toStrictEqual([
			'bottomBorder',
			'topBorder',
			'leftBorder',
			'rightBorder',
			'noBorder',
			'allBorders',
			'outsideBorders',
			'insideBorders',
			'insideHorizontalBorder',
			'insideVerticalBorder',
			'diagonalDownBorder',
			'diagonalUpBorder',
		]);
		expect(buildRibbonGallery('tableBorders', { element: null }).disabled).toBe(true);
	});

	it('draws the outside of the selected range, on the neighbours too', () => {
		const data = apply('outsideBorders', { element: table(), selectedTableCells: MIDDLE });
		expect(style(data, 1, 1)).toMatchObject({
			borderTopWidth: PEN,
			borderLeftWidth: PEN,
			borderTopColor: '#000000',
		});
		expect(style(data, 1, 1).borderRightWidth).toBeUndefined();
		expect(style(data, 1, 1).borderBottomWidth).toBeUndefined();
		expect(style(data, 2, 2)).toMatchObject({ borderBottomWidth: PEN, borderRightWidth: PEN });
		// The cells across each outside edge share the line.
		expect(style(data, 0, 1).borderBottomWidth).toBe(PEN);
		expect(style(data, 3, 2).borderTopWidth).toBe(PEN);
		expect(style(data, 1, 0).borderRightWidth).toBe(PEN);
		expect(style(data, 2, 3).borderLeftWidth).toBe(PEN);
		// A corner cell outside the range is untouched.
		expect(data.rows[0]?.cells[0]?.style).toBeUndefined();
	});

	it('draws the inside lines between the selected cells only', () => {
		const data = apply('insideHorizontalBorder', {
			element: table(),
			selectedTableCells: MIDDLE,
		});
		expect(style(data, 1, 1).borderBottomWidth).toBe(PEN);
		expect(style(data, 2, 1).borderTopWidth).toBe(PEN);
		expect(style(data, 1, 1).borderTopWidth).toBeUndefined();
		expect(style(data, 1, 1).borderRightWidth).toBeUndefined();
		expect(data.rows[0]?.cells[1]?.style).toBeUndefined();
	});

	it('applies to the whole table when no cell is selected', () => {
		const data = apply('allBorders', { element: table() });
		for (const row of data.rows) {
			for (const cell of row.cells) {
				expect(cell.style).toMatchObject({
					borderTopWidth: PEN,
					borderBottomWidth: PEN,
					borderLeftWidth: PEN,
					borderRightWidth: PEN,
				});
			}
		}
	});

	it('removes every edge and diagonal with No Border', () => {
		const framed = apply('allBorders', { element: table() });
		const crossed = apply('diagonalDownBorder', {
			element: { ...table(), tableData: framed } as PptxElement,
			selectedTableCells: [{ row: 0, column: 0 }],
		});
		expect(style(crossed, 0, 0)).toMatchObject({
			borderDiagDownWidth: PEN,
			borderDiagDownColor: '#000000',
		});
		const cleared = apply('noBorder', {
			element: { ...table(), tableData: crossed } as PptxElement,
			selectedTableCells: [{ row: 0, column: 0 }],
		});
		expect(style(cleared, 0, 0)).toMatchObject({
			borderTopWidth: 0,
			borderLeftWidth: 0,
			borderBottomColor: 'transparent',
		});
		expect(style(cleared, 0, 0).borderDiagDownWidth).toBeUndefined();
		// The neighbours across the cleared cell's edges lose the shared line too.
		expect(style(cleared, 1, 0).borderTopWidth).toBe(0);
		expect(style(cleared, 0, 1).borderLeftWidth).toBe(0);
		expect(style(cleared, 1, 1).borderTopWidth).toBe(PEN);
	});

	it('does nothing for a non-table selection or an unknown item', () => {
		expect(applyRibbonGalleryItem('tableBorders', 'allBorders', { element: null })).toBeNull();
		expect(applyRibbonGalleryItem('tableBorders', 'thick', { element: table() })).toBeNull();
	});
});
