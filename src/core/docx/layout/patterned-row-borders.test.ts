// Word 16 reserves the authored width of a row's top edge above an at-least height, whatever the
// stroke's pattern: sz 4 (0.5 pt) dotted, dashed and single rows of a 467-twip minimum all measure
// 23.85 pt between their rules (mode 15, merged or not).
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 6, lineHeightOf: () => 16 };
const PX_PER_PT = 96 / 72;

async function rowHeightsPt(style: string, merged: boolean): Promise<number[]> {
	const edges = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
		.map((side) => `<w:${side} w:val="${style}" w:sz="4" w:space="0" w:color="000000"/>`)
		.join('');
	const cell = (text: string, merge = '') =>
		`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const rows = Array.from({ length: 4 }, (_, i) => {
		const merge =
			merged && i === 1 ? '<w:vMerge w:val="restart"/>' : merged && i === 2 ? '<w:vMerge/>' : '';
		return `<w:tr><w:trPr><w:trHeight w:val="467"/></w:trPr>${cell(merge === '<w:vMerge/>' ? '' : `Row ${i}`, merge)}${cell('Cell')}</w:tr>`;
	}).join('');
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>${edges}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${ns}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const box = layoutDocumentModel(model, measurer)
		.pages[0]?.columns.flatMap((column) => column.blocks)
		.find((block): block is LayoutTableBox => block.kind === 'table');
	if (!box) throw new Error('No table box');
	return box.rows.map((row) => row.heightPx / PX_PER_PT);
}

describe('a patterned top edge above an at-least row height', () => {
	it.each(['dotted', 'dashed', 'dotDash'])(
		'reserves the authored width of a %s edge, as of a single one',
		async (style) => {
			for (const merged of [false, true]) {
				const single = await rowHeightsPt('single', merged);
				const patterned = await rowHeightsPt(style, merged);
				expect(single[0]).toBeGreaterThan(23.35);
				patterned.forEach((height, index) => expect(height).toBeCloseTo(single[index]!, 3));
			}
		},
	);
});
