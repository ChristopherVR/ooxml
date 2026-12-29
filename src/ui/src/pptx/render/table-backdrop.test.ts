import type { PptxTableCell, PptxTableData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { tableCellCss } from './table-cell-css';

const PICTURE = 'data:image/png;base64,AAAA';

const data = (extra: Partial<PptxTableData> = {}): PptxTableData => ({
	columnWidths: [0.5, 0.5],
	rows: [0, 1].map(() => ({ height: 20, cells: [{ text: '' }, { text: '' }] })),
	tableFill: { schemeColor: '', image: { data: PICTURE } },
	...extra,
});

const css = (table: PptxTableData, cell: PptxTableCell | undefined, row = 1, column = 1) =>
	tableCellCss(table, cell, { rowIndex: row, cellIndex: column, rowCount: 2, columnCount: 2 });

// PowerPoint 16 stretches the picture of `a:tblPr` over the whole table and shows it wherever a
// cell has no fill.
describe('table background picture', () => {
	it('is stretched over the table, not over each cell', () => {
		const cell = css(data(), undefined);
		expect(cell.backgroundImage).toContain(PICTURE);
		expect(cell.backgroundSize).toBe('200% 200%');
		expect(cell.backgroundPosition).toBe('100% 100%');
		expect(css(data(), undefined, 0, 0).backgroundPosition).toBe('0% 0%');
	});

	it('shows under a cell with no fill, also under a style that fills the others', () => {
		const none = { text: '', style: { fillMode: 'none' } } as PptxTableCell;
		const table = data({ tableStyleId: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' });
		expect(css(table, none).backgroundImage).toContain(PICTURE);
		expect(css(table, none).backgroundSize).toBe('200% 200%');
	});

	it('leaves a cell with no fill transparent without a table background', () => {
		const none = { text: '', style: { fillMode: 'none' } } as PptxTableCell;
		const cell = css(data({ tableFill: undefined }), none);
		expect(cell.backgroundColor).toBe('transparent');
		expect(cell.backgroundImage).toBeUndefined();
	});
});

describe('a tiled cell picture', () => {
	it('repeats at its own size instead of stretching over the cell', () => {
		const style = {
			fillMode: 'image',
			backgroundImageFillData: PICTURE,
			backgroundImageFillTile: { tileScaleX: 1, tileScaleY: 1, tileAlignment: 'tl' },
		} as const;
		const cell = css(data({ tableFill: undefined }), { text: '', style });
		expect(cell.backgroundImage).toContain(PICTURE);
		expect(cell.backgroundRepeat).toBe('repeat');
		expect(cell.backgroundSize).toBe('auto');
	});
});
