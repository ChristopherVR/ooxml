import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { pageLines } from '../pdf-import/lines';
import { exportDocxPdf } from './index';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const now = new Date('2026-01-01T00:00:00Z');
const exact = (line: number, after = 0) =>
	`<w:spacing w:before="0" w:after="${after}" w:line="${line}" w:lineRule="exact"/>`;
const run = (text: string) => `<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>${text}</w:t></w:r>`;
const floating = '<w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="46"/>';
const section =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

it.each([
	[14, 300, true, 'none', 2, 1],
	[15, 300, true, 'none', 2, 1],
	[14, 300, false, 'none', 2, 1],
	[15, 300, false, 'none', 2, 1],
	[15, 305, true, 'none', 2, 2],
	[14, 300, true, 'empty', 2, 1],
	[14, 300, true, 'tiny', 1, 1],
	[15, 300, false, 'tiny', 1, 1],
] as const)(
	'matches Word PDF for mode %i, prefix line %i, floating %s and %s tail',
	async (mode, line, float, tail, pages, tablePage) => {
		const prefix = Array.from(
			{ length: 40 },
			(_, index) => `<w:p><w:pPr>${exact(line)}</w:pPr>${run('Line ' + (index + 1))}</w:p>`,
		).join('');
		const before = `<w:p><w:pPr>${exact(24, 240)}<w:jc w:val="center"/></w:pPr></w:p><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run('FOLLOW REF')}</w:p>`;
		const table = `<w:tbl><w:tblPr>${float ? floating : ''}<w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run('TABLE REF')}</w:p></w:tc></w:tr></w:tbl>`;
		const trailing =
			tail === 'empty' ? '<w:p/>' : tail === 'tiny' ? `<w:p><w:pPr>${exact(24)}</w:pPr></w:p>` : '';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body>${prefix}${before}${table}${trailing}${section}</w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = mode;
		const ids = model.blocks.map(({ id }) => id);
		const { bytes, report } = await exportDocxPdf(model, { now });
		expect(report.pages).toBe(pages);
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(pages);
		const page = await pdf.page(tablePage - 1);
		expect(pageLines(page.index, page.spans).lines.map((entry) => entry.text.trim())).toContain(
			'TABLE REF',
		);
		expect(model.blocks.map(({ id }) => id)).toEqual(ids);
		expect(model.blocks.at(-1)?.type).toBe(tail === 'none' ? 'table' : 'paragraph');
	},
);
