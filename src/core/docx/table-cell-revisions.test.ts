import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docx } from './test-support/compare-docs';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	loadDocx,
	rejectAllRevisions,
	rejectRevision,
	type Table,
} from './index';

const D = 'w:author="Other Tool" w:date="2026-12-06T10:00:00Z"';
const cell = (text: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${props}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
/** Row 1: A1, B1 inserted. Row 2: A2 deleted, B2. Row 3: A3 merged into A2's column, B3. */
const body =
	'<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
	`<w:tr>${cell('A1')}${cell('B1', `<w:cellIns w:id="1" ${D}/>`)}</w:tr>` +
	`<w:tr>${cell('A2', '<w:vMerge w:val="restart"/>')}${cell('B2', `<w:cellDel w:id="2" ${D}/>`)}</w:tr>` +
	`<w:tr>${cell('A3', `<w:vMerge/><w:cellMerge w:id="3" w:vMerge="cont" ${D}/>`)}${cell('B3')}</w:tr>` +
	'</w:tbl><w:p/>';

const xmlOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const texts = (table: Table) =>
	table.rows.map((row) => row.map((cell) => cell.paragraphs[0]?.runs[0]?.text ?? ''));

describe('tracked cell insertions, deletions and merges (ECMA-376 17.13.5.4-6)', () => {
	it('lists them as Word’s cell revisions, not as formatting', async () => {
		const { model } = await loadDocx(await docx(body));
		expect(listRevisions(model).map((entry) => [entry.id, entry.kind, entry.author])).toEqual([
			['1', 'cellInsert', 'Other Tool'],
			['2', 'cellDelete', 'Other Tool'],
			['3', 'cellMerge', 'Other Tool'],
		]);
		expect(listRevisions(acceptAllRevisions(model, { formatting: true })).length).toBe(3);
	});

	it('accepting keeps inserted cells, removes deleted ones and keeps merges, and saves', async () => {
		const loaded = await loadDocx(await docx(body));
		const accepted = acceptAllRevisions(loaded.model);
		const table = accepted.blocks[0] as Table;
		expect(texts(table)).toEqual([['A1', 'B1'], ['A2'], ['A3', 'B3']]);
		expect(table.rows[2]?.[0]?.verticalMerge).toBe('continue');
		const xml = await xmlOf(await loaded.save(accepted));
		expect(xml).not.toMatch(/cellIns|cellDel|cellMerge/);
		expect(xml).not.toContain('B2');
		expect(xml).toContain('<w:vMerge/>');
		expect(listRevisions((await loadDocx(await loaded.save(accepted))).model)).toEqual([]);
	});

	it('rejecting removes inserted cells, keeps deleted ones and restores the merge, and saves', async () => {
		const loaded = await loadDocx(await docx(body));
		const rejected = rejectAllRevisions(loaded.model);
		const table = rejected.blocks[0] as Table;
		expect(texts(table)).toEqual([['A1'], ['A2', 'B2'], ['A3', 'B3']]);
		// The merge had no original state (no vMergeOrig): the cell is no longer merged.
		expect(table.rows[2]?.[0]?.verticalMerge).toBeUndefined();
		const xml = await xmlOf(await loaded.save(rejected));
		expect(xml).not.toMatch(/cellIns|cellDel|cellMerge|B1/);
		expect(xml.match(/<w:vMerge\b/g)).toHaveLength(1);
		const reopened = await loadDocx(await loaded.save(rejected));
		expect(texts(reopened.model.blocks[0] as Table)).toEqual([['A1'], ['A2', 'B2'], ['A3', 'B3']]);
	});

	it('resolves one at a time and drops a row left without cells', async () => {
		const only =
			'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
			`<w:tr>${cell('Kept')}</w:tr><w:tr>${cell('Gone', `<w:cellIns w:id="7" ${D}/>`)}</w:tr></w:tbl><w:p/>`;
		const loaded = await loadDocx(await docx(only));
		const rejected = rejectRevision(loaded.model, '7');
		expect(texts(rejected.blocks[0] as Table)).toEqual([['Kept']]);
		const xml = await xmlOf(await loaded.save(rejected));
		expect(xml.match(/<w:tr\b/g)).toHaveLength(1);
		const accepted = acceptRevision(loaded.model, '7');
		expect(texts(accepted.blocks[0] as Table)).toEqual([['Kept'], ['Gone']]);
		expect(await xmlOf(await loaded.save(accepted))).not.toContain('cellIns');
	});
});
