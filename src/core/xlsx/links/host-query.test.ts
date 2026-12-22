import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { connectionsOf } from './connections-read';
import { importHostTable } from './get-data';
import { queryTargets } from './query-targets';
import { applyConnectionData, deleteConnection } from './session-api';

const source = 'rates?base="EUR";day=1';
const data = {
	name: 'Rates',
	columns: ['Code', 'Rate'],
	rows: [
		['USD', 1.1],
		['GBP', 0.8],
	],
	connection: { name: 'Rates', description: 'Daily rates', source },
};
const text = async (bytes: Uint8Array, part: string) =>
	(await JSZip.loadAsync(bytes)).file(part)?.async('string');

it('refreshes a host table after saving and reopening', async () => {
	const workbook = createWorkbook({ sheets: ['Main'] });
	importHostTable(createEditSession(workbook), data);
	const bytes = await saveXlsx(workbook);
	expect(await text(bytes, 'xl/connections.xml')).toContain('name="Rates"');
	expect(await text(bytes, 'xl/queryTables/queryTable1.xml')).toContain('tableColumnId="1"');
	expect(await text(bytes, 'xl/tables/table1.xml')).toContain('tableType="queryTable"');

	const reopened = await loadXlsx(bytes);
	const [connection] = connectionsOf(reopened);
	expect(connection).toMatchObject({ name: 'Rates', description: 'Daily rates', source });
	const [target] = queryTargets(reopened, connection!.id);
	expect(target).toMatchObject({ sheet: 1, headers: true, disabled: false, fields: [0, 1] });
	applyConnectionData(createEditSession(reopened), connection!.id, {
		columns: ['Code', 'Rate'],
		rows: [
			['USD', 1.2],
			['GBP', 0.9],
			['CHF', 1],
		],
	});
	expect(reopened.sheets[1]!.tables[0]!.range.end).toEqual({ row: 3, col: 1 });
	expect(getCell(reopened.sheets[1]!, 3, 0)?.value).toBe('CHF');
	const again = await saveXlsx(reopened);
	for (const part of ['xl/connections.xml', 'xl/queryTables/queryTable1.xml'])
		expect(await text(again, part)).toBe(await text(bytes, part));
});

it('refreshes before the first save, keeps user columns and undoes the import in one step', () => {
	const workbook = createWorkbook({ sheets: ['Main'] });
	const session = createEditSession(workbook);
	importHostTable(session, data);
	const [connection] = connectionsOf(workbook);
	const sheet = workbook.sheets[1]!;
	const table = sheet.tables[0]!;
	table.range = { ...table.range, end: { ...table.range.end, col: 2 } };
	table.columns = [...table.columns, { name: 'Note' }];
	session.setCellValue(1, 0, 2, 'Note');
	session.setCellValue(1, 1, 2, 'mine');
	expect(queryTargets(workbook)[0]?.fields).toEqual([0, 1, 'keep']);
	applyConnectionData(session, connection!.id, {
		columns: ['Code', 'Rate'],
		rows: [
			['JPY', 160],
			['GBP', 1],
		],
	});
	expect(getCell(sheet, 1, 0)?.value).toBe('JPY');
	expect(getCell(sheet, 1, 2)?.value).toBe('mine');

	const other = createWorkbook();
	const edit = createEditSession(other);
	importHostTable(edit, data);
	edit.undo();
	expect(connectionsOf(other)).toEqual([]);
	expect(other.sheets).toHaveLength(1);
});

it('adds to existing connections without touching them, and marks a deleted one', async () => {
	const original = readFileSync(
		new URL('../__fixtures__/excel-connection-text-query.xlsx', import.meta.url),
	);
	const workbook = await loadXlsx(original);
	const session = createEditSession(workbook);
	importHostTable(session, { ...data, connection: { name: 'People' } });
	expect(connectionsOf(workbook)[1]).toMatchObject({ id: 2, name: 'People 2' });
	const before = (await text(original, 'xl/connections.xml'))!;
	const bytes = await saveXlsx(workbook);
	const after = (await text(bytes, 'xl/connections.xml'))!;
	expect(after.startsWith(before.slice(0, before.lastIndexOf('</connections>')))).toBe(true);
	expect(await text(bytes, 'xl/queryTables/queryTable1.xml')).toBe(
		await text(original, 'xl/queryTables/queryTable1.xml'),
	);
	expect(deleteConnection(session, 2)).toBe('marked');
	const reopened = await loadXlsx(await saveXlsx(workbook));
	expect(connectionsOf(reopened).map((c) => c.id)).toEqual([1]);
	expect(queryTargets(reopened, 2)[0]?.disabled).toBe(true);
});

it('loads plain data when the host names no usable connection', () => {
	const unusable: unknown[] = [
		undefined,
		{ name: '  ' },
		{ name: 'a\u0000' },
		{ name: 'Rates', source: 'x'.repeat(5_000) },
	];
	for (const connection of unusable) {
		const workbook = createWorkbook();
		importHostTable(createEditSession(workbook), { ...data, connection } as typeof data);
		expect(workbook.dataConnections).toBeUndefined();
		expect(workbook.sheets[1]!.tables[0]!.hostQuery).toBeUndefined();
	}
});
