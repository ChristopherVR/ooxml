import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createEditSession, type EditSession } from '../edit';
import { importHostTable } from '../links/get-data';
import { applyConnectionData, deleteConnection } from '../links/session-api';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/${name}.xlsx`, import.meta.url));

/** The parts of a saved query: its names, its fields, its table's columns and the connections. */
async function saved(edit: EditSession) {
	const zip = await JSZip.loadAsync(await saveXlsx(edit.workbook));
	const text = async (part: string) => (await zip.file(part)?.async('string')) ?? '';
	const all = (xml: string, pattern: RegExp) => [...xml.matchAll(pattern)].map((m) => m[1]);
	const query = await text('xl/queryTables/queryTable1.xml');
	const book = await text('xl/workbook.xml');
	return {
		query,
		names: all(book, /<definedName ([^/]*)<\/definedName>/g),
		fields: all(query, /<queryTableField ([^/]*)\/>/g),
		columns: all(await text('xl/tables/table1.xml'), /<tableColumn ([^/>]*)/g),
		connections: await text('xl/connections.xml'),
	};
}
const local = (ref: string, sheet = 'Rates') =>
	`name="ExternalData_1" localSheetId="1" hidden="1">${sheet}!${ref}`;

/** `excel-query-table.xlsx`, saved by Excel 16: a query table in A1:B3 of Rates. */
async function edited(edit: (s: EditSession) => void) {
	const session = createEditSession(await loadXlsx(fixture('excel-query-table')));
	edit(session);
	return saved(session);
}

// Excel 16 cannot open a file whose query table has no name of its sheet with exactly these cells.
describe('the name of a query table', () => {
	it.each<[string, string, (s: EditSession) => void]>([
		['nothing', '$A$1:$B$3', () => undefined],
		[
			'a longer result',
			'$A$1:$B$4',
			(s) =>
				applyConnectionData(s, 1, {
					columns: ['Code', 'Rate'],
					rows: [
						['USD', 1.2],
						['GBP', 0.9],
						['CHF', 1],
					],
				}),
		],
		['a totals row', '$A$1:$B$3', (s) => s.updateTable(1, 'Table1', { totalsRow: true })],
		['no header row', '$A$2:$B$3', (s) => s.updateTable(1, 'Table1', { headerRow: false })],
		['a taller table', '$A$1:$B$6', (s) => s.resizeTable(1, 'Table1', parseRange('A1:B6')!)],
		[
			'a column of the user after it',
			'$A$1:$B$3',
			(s) => s.resizeTable(1, 'Table1', parseRange('A1:C3')!),
		],
		['a column of the user in it', '$A$1:$C$3', (s) => s.insertColumns(1, 1, 1)],
		['a column less', '$A$1:$A$3', (s) => s.deleteColumns(1, 1, 1)],
		['rows above it', '$A$3:$B$5', (s) => s.insertRows(1, 0, 2)],
	])('follows %s', async (_what, range, edit) => {
		expect((await edited(edit)).names).toEqual([local(range)]);
	});

	it('leaves a name of the user alone that is spelled like the one of the query', async () => {
		const workbook = await loadXlsx(fixture('excel-query-table'));
		const [own] = workbook.definedNames;
		own!.formula = '5';
		const { names, query } = await saved(createEditSession(workbook));
		expect(names).toHaveLength(2);
		expect(names[0]).toMatch(/^name="ExternalData_1".*>5$/);
		expect(names[1]).toBe('name="ExternalData_2" localSheetId="1" hidden="1">Rates!$A$1:$B$3');
		expect(query).toContain('name="ExternalData_2"');
	});

	it('is written for a query of Get Data and for a file of an earlier release', async () => {
		const workbook = createWorkbook({ sheets: ['Main'] });
		importHostTable(createEditSession(workbook), {
			name: 'Rates',
			columns: ['Code', 'Rate'],
			rows: [['USD', 1.1]],
			connection: { name: 'Rates' },
		});
		const first = await saved(createEditSession(workbook));
		expect(first.names).toEqual([local('$A$1:$B$2')]);
		expect(first.query).toContain(' name="ExternalData_1"');

		// Releases up to 3.4.1 named the query after its table and wrote no defined name.
		const zip = await JSZip.loadAsync(await saveXlsx(workbook));
		const patch = async (part: string, from: RegExp, to: string) =>
			zip.file(part, (await zip.file(part)!.async('string')).replace(from, to));
		await patch('xl/workbook.xml', /<definedNames>.*<\/definedNames>/, '');
		await patch('xl/queryTables/queryTable1.xml', /ExternalData_1/, 'Table1');
		const old = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const healed = await saved(createEditSession(old));
		expect(healed.names).toEqual(first.names);
		expect(healed.query).toBe(first.query);
	});

	it('goes with the query table once the cells of a query are deleted', async () => {
		const workbook = await loadXlsx(fixture('excel-connection-text-query'));
		const session = createEditSession(workbook);
		session.deleteColumns(0, 0, 1);
		expect((await saved(session)).names).toEqual([
			expect.stringMatching(/^name="people" .*Sheet1!\$A\$1:\$A\$3$/),
		]);
		session.deleteRows(0, 0, 3);
		expect((await saved(session)).query).toBe('');
	});
});

describe('the fields of a query table', () => {
	it('lists a column of the user where it stands', async () => {
		const { query, fields, columns } = await edited((s) => s.insertColumns(1, 1, 1));
		expect(fields).toEqual([
			'id="1" name="Code" tableColumnId="1"',
			'id="3" dataBound="0" tableColumnId="3"',
			'id="2" name="Rate" tableColumnId="2"',
		]);
		expect(query).toContain('nextId="4"');
		expect(query).not.toContain('unboundColumns');
		expect(columns.map((column) => /queryTableFieldId="(\d+)"/.exec(column!)?.[1])).toEqual([
			'1',
			'3',
			'2',
		]);
	});

	it('counts the columns of the user outside those of the provider', async () => {
		const { query } = await edited((s) => s.resizeTable(1, 'Table1', parseRange('A1:C3')!));
		expect(query).toContain('unboundColumnsRight="1"');
	});

	it('names the columns of the provider that were deleted', async () => {
		const { query, fields } = await edited((s) => s.deleteColumns(1, 1, 1));
		expect(fields).toEqual(['id="1" name="Code" tableColumnId="1"']);
		expect(query).toContain(
			'</queryTableFields><queryTableDeletedFields count="1"><deletedField name="Rate"/></queryTableDeletedFields>',
		);
	});

	it('says when the table has no header row', async () => {
		const { query } = await edited((s) => s.updateTable(1, 'Table1', { headerRow: false }));
		expect(query).toMatch(/<queryTable [^>]*headers="0"/);
		expect(query).toMatch(/<queryTableRefresh [^>]*headersInLastRefresh="0"/);
	});
});

describe('a deleted connection', () => {
	it('keeps its number for the query table, without its command', async () => {
		const { connections } = await edited((s) => deleteConnection(s, 1));
		expect(connections).toMatch(/<connection [^>]*deleted="1"/);
		expect(connections).toContain('<dbPr connection="" command=""/>');
		expect(connections).not.toContain('description=');
	});

	it.each<[string, (s: EditSession) => void]>([
		['table', (s) => s.convertTableToRange(1, 'Table1')],
		['sheet', (s) => s.deleteSheet(1)],
	])('leaves the file once its %s is gone too', async (_what, remove) => {
		const { connections } = await edited((s) => {
			deleteConnection(s, 1);
			remove(s);
		});
		expect(connections).toBe('');
	});
});
