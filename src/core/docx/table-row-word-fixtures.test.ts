import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { acceptRevision, listRevisions, loadDocx, rejectRevision, type Table } from './index';

// Saved by Word 16 with Track Changes on (`__fixtures__/table-rows/generate.ps1`).
const fixture = (name: string) =>
	new Uint8Array(readFileSync(join(__dirname, '__fixtures__/table-rows', `${name}.docx`)));
const texts = (table: Table) =>
	table.rows.map((row) => row.map((cell) => cell.paragraphs[0]?.runs.map((r) => r.text).join('')));
const xmlOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const tableOf = (blocks: readonly { type: string }[]) =>
	blocks.find((block): block is Table => block.type === 'table')!;

describe('Word 16 tracked row insertions and deletions', () => {
	it('rejecting the row deletion alone restores the row as Word does', async () => {
		const loaded = await loadDocx(fixture('row-delete'));
		const row = listRevisions(loaded.model).find((entry) => entry.row)!;
		const rejected = rejectRevision(loaded.model, row.id);
		expect(listRevisions(rejected)).toEqual([]);
		const expected = await loadDocx(fixture('row-delete-rejected'));
		expect(texts(tableOf(rejected.blocks))).toEqual(texts(tableOf(expected.model.blocks)));
		expect(await xmlOf(await loaded.save(rejected))).not.toMatch(/<w:(?:ins|del)\b/);
	});

	it('accepting the row deletion removes the row as Word does', async () => {
		const loaded = await loadDocx(fixture('row-delete'));
		const row = listRevisions(loaded.model).find((entry) => entry.row)!;
		const accepted = acceptRevision(loaded.model, row.id);
		const expected = await loadDocx(fixture('row-delete-accepted'));
		expect(texts(tableOf(accepted.blocks))).toEqual(texts(tableOf(expected.model.blocks)));
	});

	it('accepting the row insertion alone leaves no marks; rejecting removes the row', async () => {
		const loaded = await loadDocx(fixture('row-insert-above'));
		const row = listRevisions(loaded.model).find((entry) => entry.row)!;
		expect(listRevisions(acceptRevision(loaded.model, row.id))).toEqual([]);
		const rejected = rejectRevision(loaded.model, row.id);
		const expected = await loadDocx(fixture('row-insert-rejected'));
		expect(texts(tableOf(rejected.blocks))).toEqual(texts(tableOf(expected.model.blocks)));
	});

	it('lists an inserted column as Word does: one Formatted Table change', async () => {
		const { model } = await loadDocx(fixture('col-insert'));
		expect(listRevisions(model).map((entry) => entry.kind)).toEqual(['tableChange']);
	});
});
