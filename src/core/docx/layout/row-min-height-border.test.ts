import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { docx } from '../test-support/compare-docs';
import { createFakeMeasurer, layoutDocumentModel } from './index';
import type { LayoutTableBox } from './result';

const side = (style: string, size: number) =>
	`w:val="${style}" w:sz="${size}" w:space="0" w:color="auto"`;

/** Two rows of one empty cell with a 476 twip (23.8 pt) minimum, single 1 pt rules between them. */
const table = (vertical: string) => {
	const cell = `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:tcBorders><w:top ${side('single', 8)}/><w:left ${side(vertical, 6)}/><w:bottom ${side('single', 8)}/><w:right ${side(vertical, 6)}/></w:tcBorders></w:tcPr><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:sz w:val="18"/></w:rPr></w:pPr></w:p></w:tc>`;
	const row = `<w:tr><w:trPr><w:trHeight w:val="476"/></w:trPr>${cell}</w:tr>`;
	return `<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row}${row}</w:tbl>`;
};

async function rowPitch(vertical: string): Promise<number> {
	const { model } = await loadDocx(await docx(table(vertical)));
	const { pages } = layoutDocumentModel(model, createFakeMeasurer());
	const box = pages[0]!.columns[0]!.blocks.find(
		(block) => block.kind === 'table',
	) as LayoutTableBox;
	return box.rows[1]!.yPx - box.rows[0]!.yPx;
}

it('keeps a row minimum between the strokes whatever the side borders (Word, 2056 Henallux)', async () => {
	// Word sets the 23.8 pt minimum below the 1 pt top rule: rows 24.8 pt apart, with single side
	// rules (border frame model) as with double ones, where the minimum used to swallow the rule.
	const single = await rowPitch('single');
	expect(single).toBeCloseTo(((476 / 20 + 1) * 96) / 72, 1);
	expect(await rowPitch('double')).toBeCloseTo(single, 1);
});
