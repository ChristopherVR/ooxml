import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { cellVerticalOffset, type LayoutTableBox } from './result';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const grid = '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>';
const tc = (body: string, properties = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${properties}</w:tcPr>${body}</w:tc>`;

async function tables(align: 'top' | 'center'): Promise<LayoutTableBox[]> {
	const fillers = Array.from({ length: 40 }, (_, i) => p(`Filler ${i + 1}`)).join('');
	const merge = Array.from({ length: 20 }, (_, i) => p(`Merged line ${i + 1}`)).join('');
	const rows = Array.from({ length: 4 }, (_, i) => {
		const vMerge = i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>';
		const props = `${vMerge}<w:vAlign w:val="${align}"/>`;
		return `<w:tr>${tc(p(`Row ${i + 1}`))}${tc(i ? '<w:p/>' : merge, props)}</w:tr>`;
	}).join('');
	const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
		.map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
		.join('');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${fillers}<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>${grid}${rows}</w:tbl><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${w}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, {
		widthOf: (value) => value.length * 6,
		lineHeightOf: () => 18.4,
	}).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutTableBox => block.kind === 'table'),
		),
	);
}

describe('a vertically centred merge whose last row overflows the page (#801)', () => {
	it('starts the overflowing merge at the same top as top-aligned text', async () => {
		const centred = await tables('center');
		const top = await tables('top');
		expect(centred).toHaveLength(2);
		expect(top).toHaveLength(2);
		const first = centred[0]!.rows[0]!;
		const topFirst = top[0]!.rows[0]!;
		expect(first.cells[1]).toHaveLength(10);
		expect(topFirst.cells[1]).toHaveLength(10);
		const words = centred.flatMap((part) =>
			part.rows.flatMap((row) =>
				(row.cells[1] ?? []).map((box) =>
					box.lines
						.map((line) => line.fragments.map((fragment) => fragment.text).join(''))
						.join(''),
				),
			),
		);
		expect(words).toEqual(Array.from({ length: 20 }, (_, i) => `Merged line ${i + 1}`));
		expect(
			first.cells[1]![0]!.yPx + cellVerticalOffset(first.geometry![1]!, first.heightPx),
		).toBeCloseTo(topFirst.cells[1]![0]!.yPx, 5);
	});
});
