import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const margins =
	'<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="0" w:gutter="0"/>';

/** A table filling its page but 8 pt, then the empty mark of a continuous break to `paper`. */
async function pagesWith(paper: string) {
	const table =
		'<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>' +
		'<w:tr><w:trPr><w:trHeight w:hRule="exact" w:val="13800"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>' +
		'<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
	const mark = `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11900" w:h="16840"/>${margins}</w:sectPr></w:pPr></w:p>`;
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body>${table}${mark}<w:p><w:r><w:t>Next section</w:t></w:r></w:p>` +
			`<w:sectPr><w:type w:val="continuous"/>${paper}${margins}</w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, createFakeMeasurer()).pages;
}

// M-74 p. 16: a table ends 5 pt above the bottom margin, then the empty mark of a continuous
// break to a slightly different paper size (11906 x 16838 after 11900 x 16840). The new paper
// starts a new page anyway, and Word keeps the mark on the table's page as it does for a new-page
// break: no blank page.
describe('the empty mark of a continuous break to another paper size', () => {
	it('stays on the table page instead of spilling onto a page of its own', async () => {
		const pages = await pagesWith('<w:pgSz w:w="11906" w:h="16838"/>');
		expect(pages).toHaveLength(2);
		expect(pages[1]?.sectionIndex).toBe(1);
	});
});
