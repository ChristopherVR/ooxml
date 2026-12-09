import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph, LayoutTable } from './input';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const box = `<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="4" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="4" w:color="auto"/></w:pBdr>`;
const between = `<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/><w:between w:val="dotted" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>`;
const paragraph = (border: string, text: string) =>
	`<w:p><w:pPr>${border}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

async function cellParagraphs(border: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>` +
			paragraph(border, 'One') +
			paragraph(border, 'Two') +
			paragraph(border, 'Three') +
			`</w:tc></w:tr></w:tbl><w:p/><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const table = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
	return table.rows[0]!.cells[0]!.paragraphs as LayoutParagraph[];
}

describe('bordered paragraphs in a table cell', () => {
	// M-123: form lines in a cell, each paragraph with the same box borders. Word draws them as one
	// box, as in the body: no top and bottom lines (nor their gaps) between the paragraphs.
	it('share one box like body paragraphs', async () => {
		const [one, two, three] = await cellParagraphs(box);
		expect(one!.borders?.top).toBeDefined();
		expect(one!.borders?.bottom).toBeUndefined();
		expect(two!.borders?.top).toBeUndefined();
		expect(two!.borders?.bottom).toBeUndefined();
		expect(three!.borders?.top).toBeUndefined();
		expect(three!.borders?.bottom).toBeDefined();
		expect(one!.borderJoinNext).toBe(true);
		expect(two!.borders?.left).toBeDefined();
	});

	it('draw the between line inside the cell group', async () => {
		const [one, two] = await cellParagraphs(between);
		expect(one!.borders?.bottom).toBeUndefined();
		expect(two!.borders?.top).toMatchObject({ style: 'dotted' });
	});
});
