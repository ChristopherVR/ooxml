// Structure edits of tables with more than plain text in them: fields, hyperlinks and bookmarks in
// cells, row exceptions, tracked row and cell changes and content controls around rows, cells and
// paragraphs. The saved XML follows what Word 16 saves for the same edit (Rows.Add, Columns.Add,
// Cells.Merge and Rows.Delete on the same tables, probed through COM).
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import type { Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import { deleteColumns, deleteRow, insertColumn, insertRow } from './table-structure';
import { mergeCells } from './table-structure-merge';
import { expectTable, must } from './test-support/access';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
let serial = 0;
const newId = () => `fresh-${++serial}`;
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (text: string, props = '', content = p(text)) =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
const tr = (cells: string, trPr = '', pre = '') =>
	`<w:tr>${pre}${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells}</w:tr>`;
const row = (n: number, trPr = '', pre = '') =>
	tr([1, 2, 3].map((c) => tc(`r${n}c${c}`)).join(''), trPr, pre);
const doc = (rows: string) =>
	`<w:document xmlns:w="${ns}" xmlns:r="${r}"><w:body><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>` +
	`<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
	`${rows}</w:tbl><w:p/><w:sectPr/></w:body></w:document>`;
const sdt = (id: number, content: string) =>
	`<w:sdt><w:sdtPr><w:alias w:val="Control ${id}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const FIELD =
	'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
	'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const LINK = '<w:p><w:hyperlink w:anchor="target"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>';
const INS = '<w:ins w:id="1" w:author="Test User" w:date="2026-12-06T00:00:00Z"/>';
const TBLPREX =
	'<w:tblPrEx><w:tblBorders><w:top w:val="double" w:sz="4" w:space="0" w:color="FF0000"/></w:tblBorders></w:tblPrEx>';

async function open(xml: string) {
	const zip = new JSZip();
	zip.file('word/document.xml', xml);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return { loaded, table: expectTable(loaded.model.blocks[0]) };
}

/** Puts an edit's result into the model the way the editor does, then saves. */
async function apply(
	loaded: Awaited<ReturnType<typeof open>>['loaded'],
	table: Table,
	result?: Table,
) {
	const edited = must(result, 'the edit result');
	table.rows = edited.rows;
	if (edited.grid) table.grid = edited.grid;
	if (edited.rowProperties) table.rowProperties = edited.rowProperties;
	else delete table.rowProperties;
	const bytes = await loaded.save();
	const xml = must(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string'));
	const reread = expectTable((await loadDocx(bytes)).model.blocks[0]);
	expect(tableGrid(reread), 'the saved table tiles its grid').toBeDefined();
	return { xml, reread };
}

const rowsOf = (xml: string) => [...xml.matchAll(/<w:tr>[\s\S]*?<\/w:tr>/g)].map((m) => m[0]);
const text = (cell: TableCell) =>
	cell.paragraphs.map((q) => q.runs.map((run) => run.text).join('')).join('/');
const textOf = (table: Table) => table.rows.map((cells) => cells.map(text));

describe('restructuring tables with content the plain table editors cannot rebuild', () => {
	it('opens fields, hyperlinks and bookmarks in cells for structure edits, without the notice', async () => {
		const { loaded, table } = await open(
			doc(
				tr(tc('', '', FIELD) + tc('', '', LINK) + tc('r1c3')) +
					tr(
						tc(
							'',
							'',
							'<w:p><w:bookmarkStart w:id="7" w:name="b"/><w:r><w:t>r2c1</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>',
						) +
							tc('r2c2') +
							tc('r2c3'),
					),
			),
		);
		expect(table.restructurable).toBe(true);
		expect(loaded.model.warnings.join(' ')).not.toContain('cannot be edited yet');
		const merged = mergeCells(table, { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 1 }, newId);
		const { xml, reread } = await apply(loaded, table, merged);
		const [first] = rowsOf(xml);
		// Word 16 keeps both paragraphs, the field and the hyperlink, in the merged cell.
		expect(first).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>');
		expect(first).toContain('<w:hyperlink w:anchor="target">');
		expect(first).toContain('<w:gridSpan w:val="2"/>');
		expect(xml).toContain('<w:bookmarkStart w:id="7" w:name="b"/>');
		expect(reread.rows[0]).toHaveLength(2);
	});

	it.each([
		['a plain table', row(3)],
		['a merged table', tr(tc('r3c1', '<w:gridSpan w:val="2"/>') + tc('r3c3'))],
	])(
		'copies a row exception (w:tblPrEx) to the row inserted from that row: %s',
		async (_, last) => {
			const xml = doc(row(1) + row(2, '', TBLPREX) + last);
			const exceptions = (saved: string) => rowsOf(saved).map((x) => x.includes('w:val="double"'));
			const { loaded, table } = await open(xml);
			const below = await apply(loaded, table, insertRow(table, 1, 'below', newId));
			expect(exceptions(below.xml)).toEqual([false, true, true, false]);
			const again = await open(xml);
			const above = await apply(
				again.loaded,
				again.table,
				insertRow(again.table, 1, 'above', newId),
			);
			// Word copies the row the insert is made from, also when the new row goes above it.
			expect(exceptions(above.xml)).toEqual([false, true, true, false]);
			const top = await open(xml);
			const first = await apply(top.loaded, top.table, insertRow(top.table, 0, 'below', newId));
			expect(exceptions(first.xml)).toEqual([false, false, true, false]);
		},
	);

	it('leaves tracked row insertions and property changes on their own row', async () => {
		const changed =
			'<w:cantSplit/><w:trPrChange w:id="2" w:author="Test User" w:date="2026-12-06T00:00:00Z"><w:trPr/></w:trPrChange>';
		const { loaded, table } = await open(doc(row(1) + row(2, INS) + row(3, changed)));
		expect(table.restructurable).toBe(true);
		const once = await apply(loaded, table, insertRow(table, 1, 'below', newId));
		expect(rowsOf(once.xml).map((x) => x.includes('<w:ins '))).toEqual([false, true, false, false]);
		const again = await open(doc(row(1) + row(2, INS) + row(3, changed)));
		const twice = await apply(again.loaded, again.table, insertRow(again.table, 2, 'below', newId));
		const added = must(rowsOf(twice.xml)[3]);
		expect(added).toContain('<w:cantSplit/>');
		expect(added).not.toContain('trPrChange');
		expect(rowsOf(twice.xml)[2]).toContain('trPrChange');
	});

	it('keeps tracked cell property changes on the cell and off the cells copied from it', async () => {
		const change =
			'<w:shd w:val="clear" w:color="auto" w:fill="00FF00"/><w:tcPrChange w:id="3" w:author="Test User" w:date="2026-12-06T00:00:00Z"><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr></w:tcPrChange>';
		const { loaded, table } = await open(
			doc(tr(tc('r1c1', change) + tc('r1c2') + tc('r1c3')) + row(2)),
		);
		expect(table.restructurable).toBe(true);
		const { xml } = await apply(loaded, table, insertRow(table, 0, 'below', newId));
		const [first, added] = rowsOf(xml);
		expect(first).toContain('tcPrChange');
		expect(added).toContain('w:fill="00FF00"');
		expect(added).not.toContain('tcPrChange');
	});

	it('puts a row inserted beside a row control outside it, and unwraps the control of a deleted row', async () => {
		const xml = doc(row(1) + sdt(111, row(2)) + row(3));
		const { loaded, table } = await open(xml);
		expect(table.restructurable).toBe(true);
		const inserted = await apply(loaded, table, insertRow(table, 1, 'below', newId));
		expect(inserted.xml).toMatch(
			/<w:sdtContent><w:tr>[\s\S]*r2c3[\s\S]*?<\/w:tr><\/w:sdtContent><\/w:sdt><w:tr>/,
		);
		expect(inserted.reread.rowProperties?.[1]?.contentControl?.id).toBe('111');
		expect(inserted.reread.rowProperties?.[2]?.contentControl).toBeUndefined();
		const again = await open(xml);
		const deleted = await apply(again.loaded, again.table, deleteRow(again.table, 1));
		expect(deleted.xml).not.toContain('<w:sdt>');
		expect(textOf(deleted.reread)).toEqual([
			['r1c1', 'r1c2', 'r1c3'],
			['r3c1', 'r3c2', 'r3c3'],
		]);
	});

	it('puts a column inserted beside a cell control outside it, and removes the control with its column', async () => {
		const xml = doc(tr(tc('r1c1') + sdt(222, tc('r1c2')) + tc('r1c3')) + row(2));
		const { loaded, table } = await open(xml);
		expect(table.restructurable).toBe(true);
		const inserted = await apply(loaded, table, insertColumn(table, 1, 'right', newId));
		expect(inserted.xml).toMatch(
			/r1c2<\/w:t><\/w:r><\/w:p><\/w:tc><\/w:sdtContent><\/w:sdt><w:tc>/,
		);
		expect(inserted.reread.rows[0]?.[1]?.contentControl?.id).toBe('222');
		expect(inserted.reread.rows[0]?.[2]?.contentControl).toBeUndefined();
		const again = await open(xml);
		const deleted = await apply(again.loaded, again.table, deleteColumns(again.table, 1, 1));
		expect(deleted.xml).not.toContain('<w:sdt>');
		expect(textOf(deleted.reread)[0]).toEqual(['r1c1', 'r1c3']);
	});

	it('keeps a control around paragraphs in a cell through a row insert and a merge', async () => {
		const xml = doc(tr(tc('r1c1') + tc('', '', sdt(333, p('ctl'))) + tc('r1c3')) + row(2));
		const { loaded, table } = await open(xml);
		expect(table.restructurable).toBe(true);
		const merged = mergeCells(table, { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 1 }, newId);
		const { xml: saved, reread } = await apply(loaded, table, merged);
		expect(saved).toContain('<w:id w:val="333"/>');
		expect(textOf(reread)[0]).toEqual(['r1c1/ctl', 'r1c3']);
		expect(reread.rows[0]?.[0]?.paragraphs[1]?.contentControl?.id).toBe('333');
	});

	it('moves the edges of a bookmark out of a deleted row, as Word does', async () => {
		const start = tc(
			'',
			'',
			'<w:p><w:bookmarkStart w:id="5" w:name="span"/><w:r><w:t>r1c1</w:t></w:r></w:p>',
		);
		const end = tc('', '', '<w:p><w:r><w:t>r2c2</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>');
		const xml = doc(
			tr(start + tc('r1c2') + tc('r1c3')) + tr(tc('r2c1') + end + tc('r2c3')) + row(3),
		);
		const first = await open(xml);
		const withoutFirst = await apply(first.loaded, first.table, deleteRow(first.table, 0));
		// The start moves to the start of the next row's first cell.
		expect(rowsOf(withoutFirst.xml)[0]).toMatch(
			/<w:p><w:bookmarkStart w:id="5" w:name="span"\/><w:r><w:t>r2c1/,
		);
		expect(withoutFirst.xml.match(/w:bookmarkEnd w:id="5"/g)).toHaveLength(1);
		const second = await open(xml);
		const withoutSecond = await apply(second.loaded, second.table, deleteRow(second.table, 1));
		// The end moves to the end of the row before.
		expect(rowsOf(withoutSecond.xml)[0]).toContain(
			'r1c3</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>',
		);
		const both = await open(xml);
		const once = must(deleteRow(both.table, 0));
		const gone = await apply(both.loaded, both.table, deleteRow(once, 0));
		expect(gone.xml).not.toContain('w:id="5"');
	});

	it.each([
		[
			'a row offset',
			doc(row(1) + tr(tc('r2c2') + tc('r2c3'), '<w:gridBefore w:val="1"/>') + row(3)),
		],
		[
			'a legacy horizontal merge',
			doc(tr(tc('a', '<w:hMerge w:val="restart"/>') + tc('b', '<w:hMerge/>') + tc('c')) + row(2)),
		],
	])('still keeps the structure of a table with %s', async (_name, xml) => {
		const { loaded, table } = await open(xml);
		expect(table.restructurable).toBeUndefined();
		expect(loaded.model.warnings.join(' ')).toContain('short of the grid (gridBefore, gridAfter)');
	});
});
