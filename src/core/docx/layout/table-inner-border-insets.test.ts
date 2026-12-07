import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

// Word 16, mode 15: a table with no outer border and one vertical rule between its two 120 pt
// cells. Word centres the rule on the gridline and starts the second cell's text at its margin, or
// at half the rule when that is wider, from the gridline: 5.4 pt with 0.5 and 6 pt rules and the
// default margin, 3 pt with a 6 pt rule and no margin.
it.each([
	[4, 108, 5.4],
	[48, 108, 5.4],
	[48, 0, 3],
])(
	'starts the text after a %i eighths inner rule with margin %i at %f pt from the gridline',
	async (size, margin, offset) => {
		const rule = `w:val="single" w:sz="${size}" w:space="0" w:color="000000"`;
		const cell = (borders: string, text: string) =>
			`<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:tcBorders>${borders}</w:tcBorders>` +
			`<w:tcMar><w:left w:w="${margin}" w:type="dxa"/><w:right w:w="${margin}" w:type="dxa"/></w:tcMar>` +
			`</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body>` +
				'<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
				'<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr>' +
				cell(`<w:right ${rule}/>`, 'a') +
				cell(`<w:left ${rule}/>`, 'b') +
				'</w:tr></w:tbl><w:p/>' +
				'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>' +
				'</w:body></w:document>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = 15;
		const page = layoutDocumentModel(model, {
			widthOf: (t) => t.length * 7,
			lineHeightOf: () => 18,
		}).pages[0]!;
		const table = page.columns[0]!.blocks.find(
			(block): block is LayoutTableBox => block.kind === 'table',
		)!;
		const [first, second] = table.rows[0]!.geometry!;
		const border = second!.borderInsetsReserved ? 0 : (second!.borders?.left?.widthPx ?? 0);
		const text = second!.xPx + border + second!.paddingLeftPx;
		expect((text - (first!.xPx + 160)) * 0.75).toBeCloseTo(offset, 1);
	},
);
