// Legacy horizontal merges and custom XML around rows and cells, read and restructured. Word 16
// shows a `restart` cell and its `continue` cells as one cell (Rows(1).Cells.Count, Cell(1,1)
// through COM) and opens the gridSpan form the writer saves without repair.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import type { Table } from './model';
import { tableGrid } from './table-grid';
import { deleteRow, insertColumn, insertRow } from './table-structure';
import { expectTable, must } from './test-support/access';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
let serial = 0;
const newId = () => `fresh-${++serial}`;
const p = (text: string) => (text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : '<w:p/>');
const tc = (text: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr>${p(text)}</w:tc>`;
const row = (n: number) => `<w:tr>${[1, 2, 3].map((c) => tc(`r${n}c${c}`)).join('')}</w:tr>`;
const doc = (rows: string) =>
	`<w:document xmlns:w="${ns}"><w:body><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>` +
	`<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
	`${rows}</w:tbl><w:p/><w:sectPr/></w:body></w:document>`;
const HMERGE = doc(
	`<w:tr>${tc('r1c1', '<w:hMerge w:val="restart"/>')}${tc('', '<w:hMerge/>')}${tc('r1c3')}</w:tr>` +
		row(2) +
		row(3),
);

async function open(xml: string) {
	const zip = new JSZip();
	zip.file('word/document.xml', xml);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	const loaded = await loadDocx(bytes);
	return { bytes, loaded, table: expectTable(loaded.model.blocks[0]) };
}

async function save(
	loaded: Awaited<ReturnType<typeof open>>['loaded'],
	table: Table,
	result?: Table,
) {
	const edited = must(result, 'the edit result');
	table.rows = edited.rows;
	if (edited.grid) table.grid = edited.grid;
	if (edited.rowProperties) table.rowProperties = edited.rowProperties;
	const bytes = await loaded.save();
	const xml = must(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string'));
	const reread = expectTable((await loadDocx(bytes)).model.blocks[0]);
	expect(tableGrid(reread), 'the saved table tiles its grid').toBeDefined();
	return { xml, reread };
}

const texts = (table: Table) =>
	table.rows.map((cells) =>
		cells.map((c) => c.paragraphs.map((q) => q.runs.map((r) => r.text).join('')).join('/')),
	);

describe('legacy horizontal merges (w:hMerge)', () => {
	it('reads a restart cell and its continuation as one cell spanning both columns', async () => {
		const { loaded, table } = await open(HMERGE);
		expect(texts(table)[0]).toEqual(['r1c1', 'r1c3']);
		expect(table.rows[0]?.[0]?.gridSpan).toBe(2);
		expect(table.rows[0]?.[0]?.widthTwips).toBe(4000);
		expect(table.restructurable).toBe(true);
		expect(loaded.model.warnings.join(' ')).not.toContain('row and column structure');
	});

	it('keeps the w:hMerge cells byte for byte when the table is not edited', async () => {
		const { bytes, loaded } = await open(HMERGE);
		expect(await loaded.save()).toEqual(bytes);
	});

	it('writes an edited table with gridSpan in place of hMerge, keeping text in a continuation', async () => {
		const { loaded, table } = await open(
			HMERGE.replace(`${tc('', '<w:hMerge/>')}`, tc('hidden', '<w:hMerge w:val="continue"/>')),
		);
		expect(texts(table)[0]).toEqual(['r1c1/hidden', 'r1c3']);
		const { xml, reread } = await save(loaded, table, insertRow(table, 0, 'below', newId));
		expect(xml).not.toContain('hMerge');
		expect(xml).toContain('<w:tcW w:w="4000" w:type="dxa"/><w:gridSpan w:val="2"/>');
		expect(texts(reread)).toEqual([
			['r1c1/hidden', 'r1c3'],
			['', ''],
			['r2c1', 'r2c2', 'r2c3'],
			['r3c1', 'r3c2', 'r3c3'],
		]);
	});

	it('normalises the hMerge cells of a nested table edited with its outer table', async () => {
		const inner = `<w:tbl><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr>${tc('a', '<w:hMerge w:val="restart"/>')}${tc('', '<w:hMerge/>')}</w:tr></w:tbl>`;
		const { loaded, table } = await open(
			doc(row(1).replace('<w:p><w:r><w:t>r1c1</w:t></w:r></w:p>', `${inner}<w:p/>`) + row(2)),
		);
		const { xml } = await save(loaded, table, deleteRow(table, 1));
		expect(xml).not.toContain('hMerge');
		expect(xml.match(/<w:gridSpan w:val="2"\/>/g)).toHaveLength(1);
	});
});

describe('custom XML around rows and cells', () => {
	const custom = (inner: string) =>
		`<w:customXml w:uri="urn:x" w:element="item">${inner}</w:customXml>`;

	it('restructures a table with rows in custom XML, keeping the wrapper around its rows', async () => {
		const { loaded, table } = await open(doc(row(1) + custom(row(2) + row(3))));
		expect(table.restructurable).toBe(true);
		expect(texts(table)).toHaveLength(3);
		const { xml, reread } = await save(loaded, table, insertRow(table, 1, 'below', newId));
		expect(reread.rows).toHaveLength(4);
		// The new row goes after row 2, inside the wrapper that holds rows 2 and 3.
		expect(xml).toMatch(
			/<w:customXml [^>]*><w:tr>[\s\S]*r2c1[\s\S]*<w:tr>[\s\S]*<w:tr>[\s\S]*r3c1/,
		);
	});

	it('drops custom XML that no longer holds a row', async () => {
		const { loaded, table } = await open(doc(row(1) + custom(row(2)) + row(3)));
		const { xml } = await save(loaded, table, deleteRow(table, 1));
		expect(xml).not.toContain('customXml');
		expect(xml).not.toContain('r2c1');
	});

	it('restructures a row with a cell in custom XML', async () => {
		const { loaded, table } = await open(
			doc(row(1).replace(tc('r1c2'), custom(tc('r1c2'))) + row(2)),
		);
		expect(table.restructurable).toBe(true);
		const { xml, reread } = await save(loaded, table, insertColumn(table, 1, 'right', newId));
		expect(texts(reread)[0]).toEqual(['r1c1', 'r1c2', '', 'r1c3']);
		expect(xml).toContain('<w:customXml w:uri="urn:x" w:element="item"><w:tc>');
	});
});
