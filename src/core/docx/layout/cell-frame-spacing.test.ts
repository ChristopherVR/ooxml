import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CONTENT_TYPES =
	'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
	'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ' +
	'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const SPACING = '<w:spacing w:before="120" w:after="200"/>';
const FRAME =
	'<w:framePr w:hSpace="141" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="-2510"/>';

/** The top of each paragraph in a one-cell table whose paragraphs all have 6 pt before and 10 pt after. */
async function cellTops(framed: readonly boolean[]): Promise<number[]> {
	const paragraphs = framed
		.map(
			(frame, i) =>
				`<w:p><w:pPr>${frame ? FRAME : ''}${SPACING}</w:pPr><w:r><w:t>P${i}</w:t></w:r></w:p>`,
		)
		.join('');
	const zip = new JSZip();
	zip.file('[Content_Types].xml', CONTENT_TYPES);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>` +
			`<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraphs}</w:tc></w:tr></w:tbl><w:p/>` +
			'<w:sectPr><w:pgSz w:w="12000" w:h="16000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr>' +
			'</w:body></w:document>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const page = layoutDocumentModel(model, measurer).pages[0]!;
	const table = page.columns[0]!.blocks[0] as { rows: { cells: { yPx: number }[][] }[] };
	return table.rows[0]!.cells[0]!.map((box) => Math.round(box.yPx * 10) / 10);
}

describe('paragraph spacing in a table cell around text frames', () => {
	it('collapses the spacing between ordinary paragraphs (#604)', async () => {
		// 8 px before, then 20 px lines separated by max(13.3 px after, 8 px before).
		expect(await cellTops([false, false, false])).toEqual([8, 41.3, 74.7]);
	});

	it('adds the space after and the space before where a frame starts, and collapses inside it', async () => {
		// Word lays framed paragraphs in the cell's flow but does not collapse across the frame's edge.
		expect(await cellTops([false, true, true])).toEqual([8, 49.3, 82.7]);
	});

	it('collapses them where the frame ends (Ministry internship agreement, right-hand cell)', async () => {
		expect(await cellTops([true, false])).toEqual([8, 41.3]);
		expect(await cellTops([false, true, false])).toEqual([8, 49.3, 82.7]);
	});
});
