// `w:date` of the tracked changes of tables, cells and sections, as a save may write it.
import { expect, it } from 'vitest';
import { loadDocx } from './index';
import type { Table } from './model';
import { docx, p } from './test-support/compare-docs';

const change = (name: string, prior: string, date: string) =>
	`<w:${name} w:id="1" w:author="a" w:date="${date}"><w:${prior}/></w:${name}>`;

it.each([
	['2026-01-02', '2026-01-02T00:00:00'],
	['2026-01-02T10:00:00+0200', '2026-01-02T10:00:00+02:00'],
	['2026-01-02T10:00:00.5-0530', '2026-01-02T10:00:00.5-05:30'],
	['2026-01-02T10:00:00+02:00', '2026-01-02T10:00:00+02:00'],
	['2026-01-02T10:00:00Z', '2026-01-02T10:00:00Z'],
])('reads the date %s of a tracked property change as %s', async (written, read) => {
	const cell = `<w:tc><w:tcPr><w:cellIns w:id="2" w:author="a" w:date="${written}"/></w:tcPr>${p('x')}</w:tc>`;
	const table =
		`<w:tbl><w:tblPr>${change('tblPrChange', 'tblPr', written)}</w:tblPr>` +
		`<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell}</w:tr></w:tbl>`;
	const section = `<w:p><w:pPr><w:sectPr>${change('sectPrChange', 'sectPr', written)}</w:sectPr></w:pPr></w:p>`;
	const { model } = await loadDocx(await docx(table + section));
	const [first] = model.blocks as [Table];
	expect(first.formatRevision?.date).toBe(read);
	expect(first.rows[0]![0]!.cellRevision?.date).toBe(read);
	expect(model.sections![0]!.formatRevision?.date).toBe(read);
});
