import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const courier: TextMeasurer = {
	widthOf: (text, font) =>
		[...text].filter((ch) => ch !== '\t' && ch !== '\n').length * font.sizePx * (1229 / 2048),
	lineHeightOf: (font) => font.sizePx * 1.1328,
};

const cell = (width: number, span: number, text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

describe('AutoFit column that only exists inside merged cells', () => {
	// 2405 (Word 16, mode 15): an automatic-width table whose third grid column (750 tw) only
	// appears inside a three-column and a two-column merge keeps it; it is sized from the merged
	// cells' preferred widths, and the table keeps its saved width (here the grid is narrowed to fit the probe page).
	it('takes its width from the preferred widths of the merges around it', async () => {
		const grid = [1252, 2802, 750, 2652];
		const body = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${grid
			.map((w) => `<w:gridCol w:w="${w}"/>`)
			.join('')}</w:tblGrid>
			<w:tr>${cell(7456, 4, 'Title')}</w:tr>
			<w:tr>${cell(1252, 1, 'Mme')}${cell(2802, 1, 'Nom')}${cell(3402, 2, 'Prénom')}</w:tr>
			<w:tr>${cell(4804, 3, 'Maison')}${cell(2652, 1, 'École')}</w:tr></w:tbl>`;
		const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
		const table = layoutDocumentModel(model, courier).pages[0]!.columns[0]!.blocks[0];
		if (table?.kind !== 'table') throw new Error('Expected a table');
		const widths = table.rows.map((row) =>
			(row.geometry ?? []).map((geometry) => Math.round(geometry.widthPx * 15)),
		);
		expect(widths[1]).toEqual([1252, 2802, 3402]);
		expect(widths[2]).toEqual([4804, 2652]);
	});
});
