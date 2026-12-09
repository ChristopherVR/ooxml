import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutParagraphBox, LayoutTableBox } from './result';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string, ppr = '') =>
	`<w:p><w:pPr>${ppr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (content: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (rows: string[][]) =>
	'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
	rows.map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`).join('') +
	'</w:tbl>';
const CB = '<w:spacing w:before="480" w:after="0"/><w:contextualSpacing/>';
const NC = '<w:spacing w:after="0"/><w:contextualSpacing w:val="0"/>';

/** The top of the first paragraph of each cell of the table that follows `before`, in px. */
async function cellTops(before: string, rows: string[][]) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${before}${table(rows)}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>` +
			'<w:pPr><w:spacing w:after="120"/><w:contextualSpacing/></w:pPr></w:style>' +
			'<w:style w:type="paragraph" w:styleId="Autre"><w:name w:val="Autre"/><w:basedOn w:val="Normal"/>' +
			'<w:pPr><w:spacing w:after="0"/><w:contextualSpacing w:val="0"/></w:pPr></w:style></w:styles>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, {
		widthOf: (t) => t.length * 6,
		lineHeightOf: () => 16,
	});
	const blocks = pages[0]!.columns[0]!.blocks;
	const box = blocks.find((block): block is LayoutTableBox => block.kind === 'table')!;
	return box.rows.flatMap((row) =>
		row.cells.map(
			(cellBox) => box.yPx + row.yPx + ((cellBox[0] as LayoutParagraphBox | undefined)?.yPx ?? 0),
		),
	);
}

// R-contextuel-debut-cellule.docx (Word 16): a cell's first paragraph with contextual spacing loses
// its space before beside a paragraph of its own style just before it in the document: the paragraph
// before the table for the first cell (D), the last paragraph of the previous cell for the next (D5).
describe('contextual spacing at the start of a cell', () => {
	it('drops the space before of the first cell beside a paragraph of its style before the table', async () => {
		const [same] = await cellTops(p('Avant D', NC), [[p('Cellule D', CB), p('x', NC)]]);
		const [other] = await cellTops(p('Avant D2', '<w:pStyle w:val="Autre"/>'), [
			[p('Cellule D2', CB), p('x', NC)],
		]);
		expect(other! - same!).toBeCloseTo(32);
	});

	it('drops it in the next cell beside the last paragraph of the cell before', async () => {
		const [left, right] = await cellTops(p('Avant D5', NC), [
			[p('Gauche D5', NC), p('Droite D5', CB)],
		]);
		expect(right).toBeCloseTo(left!);
	});
});

/** The tops of the paragraphs that follow a table nested in a one-cell table, in px. */
async function afterNestedTops(after: string) {
	const zip = new JSZip();
	const nested = table([[p('Dernier', NC), p('Fin', NC)]]);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
			`<w:tblGrid><w:gridCol w:w="7000"/></w:tblGrid><w:tr>${cell(nested + after + p('Repère', NC))}</w:tr></w:tbl>` +
			'<w:sectPr/></w:body></w:document>',
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>` +
			'<w:pPr><w:spacing w:after="0"/></w:pPr></w:style>' +
			'<w:style w:type="paragraph" w:styleId="Autre"><w:name w:val="Autre"/><w:basedOn w:val="Normal"/></w:style></w:styles>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, {
		widthOf: (t) => t.length * 6,
		lineHeightOf: () => 16,
	});
	const outer = pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	const paragraphs = outer.rows[0]!.cells[0]!.filter(
		(box): box is LayoutParagraphBox => box.kind === 'paragraph',
	);
	return paragraphs.at(-1)!.yPx;
}

// 2056 p. 2 (Word 16): an empty Normal paragraph with contextual spacing right under a nested table
// whose last cell ends in Normal text loses its 4 pt before, as after a table in the body.
describe('contextual spacing after a nested table', () => {
	it('drops the space before beside the last paragraph of the last cell', async () => {
		const same = await afterNestedTops(p('', CB));
		const other = await afterNestedTops(p('', CB + '<w:pStyle w:val="Autre"/>'));
		expect(other - same).toBeCloseTo(32);
	});
});
