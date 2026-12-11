import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { createFontFileMeasurer } from '../pdf-export';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measure = createFontFileMeasurer([]);
const section =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const table =
	'<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="46"/><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>TABLE REF</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const following =
	'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>FOLLOW REF</w:t></w:r></w:p>';
const exact = (line: number, after = 0) =>
	`<w:spacing w:before="0" w:after="${after}" w:line="${line}" w:lineRule="exact"/>`;

it.each([
	[12400, 24, 240, true, '', 2],
	[12200, 240, 240, true, '', 2],
	[12200, 240, 240, true, 'Marker text', 2],
	[12400, 24, 120, true, '', 1],
	[12500, 24, 120, false, '', 1],
	[12200, 240, 240, false, 'Marker text', 1],
])(
	'matches the Word 16 mark page with prefix %i, line %i, after %i, table %s and text %j',
	async (prefix, line, after, floating, text, page) => {
		const filler = Array.from({ length: 40 }, (_, index) => {
			const height = Math.floor(prefix / 40) + Number(index < prefix % 40);
			return `<w:p><w:pPr>${exact(height)}</w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>Line ${index + 1}</w:t></w:r></w:p>`;
		}).join('');
		const content = text ? `<w:r><w:t>${text}</w:t></w:r>` : '';
		const mark = `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>${exact(line, after)}<w:jc w:val="center"/></w:pPr>${content}</w:p>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body>${filler}${floating ? table : ''}${mark}${following}${section}</w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = 14;
		const { pages } = layoutDocumentModel(model, measure);
		const id = model.blocks[floating ? 41 : 40]?.id;
		expect(id).toBeDefined();
		expect(
			pages.findIndex((sheet) =>
				sheet.columns.some((column) => column.blocks.some((block) => block.blockId === id)),
			) + 1,
		).toBe(page);
	},
);
