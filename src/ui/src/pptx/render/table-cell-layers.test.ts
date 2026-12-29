import type { PptxTableCellStyle, PptxTableData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { tableCellCss } from './table-cell-css';

const position = { rowIndex: 0, cellIndex: 0, rowCount: 1, columnCount: 1 };

function cellCss(style: PptxTableCellStyle, tableFill?: PptxTableData['tableFill']) {
	const table: PptxTableData = {
		columnWidths: [1],
		rows: [{ cells: [{ text: '', style }] }],
		firstRowHeader: true,
		...(tableFill && { tableFill }),
	};
	return tableCellCss(table, table.rows[0]!.cells[0], position);
}

const half: PptxTableCellStyle = {
	fillMode: 'solid',
	backgroundColor: '#FF0000',
	backgroundAlpha: { of: '#FF0000', opacity: 0.5 },
};
const red = 'rgba(255, 0, 0, 0.5)';

describe('a see-through cell fill', () => {
	it('lies over the table background picture, in place of the band fill', () => {
		const css = cellCss(half, {
			schemeColor: '',
			image: { data: 'data:image/png;base64,AAAA' },
		});
		expect(css.backgroundImage).toContain(`linear-gradient(${red}, ${red}), url(`);
		expect(css.backgroundColor).toBe('transparent');
	});

	it('lies over a table background colour', () => {
		const css = cellCss(half, { schemeColor: '', color: '#00C800' });
		expect(css.backgroundColor).toBe('#00C800');
		expect(css.backgroundImage).toBe(`linear-gradient(${red}, ${red})`);
	});

	it('shows the slide through without a table background', () => {
		expect(cellCss(half).backgroundColor).toBe(red);
	});

	it('is opaque again once another colour is picked', () => {
		const css = cellCss({ ...half, backgroundColor: '#0000FF' });
		expect(css.backgroundColor).toBe('#0000FF');
		expect(css.backgroundImage).toBeUndefined();
	});

	it('fades a picture fill', () => {
		const css = cellCss({
			fillMode: 'image',
			backgroundImageFillData: 'data:image/png;base64,AAAA',
			backgroundImageFillOpacity: 0.4,
		});
		expect(css.backgroundImage).toMatch(/^-webkit-cross-fade\(url\(.+, 40%\)$/u);
	});
});
