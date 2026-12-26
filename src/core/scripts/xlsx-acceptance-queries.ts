// Acceptance workbooks with connections and query tables: those a host's Get Data provider names,
// and `excel-query-table.xlsx` (Excel's own save of such a table) after edits of the table. Excel
// opens a query table only when the sheet has a name for exactly the cells the query fills, so each
// edit that moves or resizes the table is one workbook. Nothing here is ever refreshed in Excel.
// Used by `xlsx-acceptance-build.ts`.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { parseRange } from '../xlsx/address';
import { createEditSession, type EditSession } from '../xlsx/edit/index';
import { connectionsOf } from '../xlsx/links/connections-read';
import { importHostTable } from '../xlsx/links/get-data';
import { applyConnectionData, deleteConnection } from '../xlsx/links/session-api';
import type { Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';
import { createWorkbook } from '../xlsx/workbook';

type Build = [string, () => Promise<Workbook> | Workbook];

const RATES = {
	name: 'Rates',
	columns: ['Code', 'Rate'],
	rows: [
		['USD', 1.1],
		['GBP', 0.8],
	],
};

type Query = 'plain' | 'source' | 'grown' | 'deleted' | 'two' | 'column' | 'all-gone';
function hostQuery(kind: Query): Workbook {
	const wb = createWorkbook({ sheets: ['Main'] });
	const s = createEditSession(wb);
	const source = kind === 'plain' ? {} : { source: 'rates?base="EUR";day=1' };
	importHostTable(s, {
		...RATES,
		connection: { name: 'Rates', description: 'Daily rates', ...source },
	});
	if (kind === 'two') importHostTable(s, { ...RATES, connection: { name: 'Rates' } });
	const { id } = connectionsOf(wb)[0]!;
	if (kind === 'grown')
		applyConnectionData(s, id, { columns: RATES.columns, rows: [...RATES.rows, ['CHF', 0.94]] });
	if (kind === 'column') s.insertColumns(1, 1, 1);
	if (kind === 'deleted' || kind === 'all-gone') deleteConnection(s, id);
	if (kind === 'all-gone') s.convertTableToRange(1, wb.sheets[1]!.tables[0]!.name);
	return wb;
}

/** Edits of the table on sheet 1 (`Rates`, A1:B3), its connection being 1. */
const EDITS: Record<string, (s: EditSession, table: string) => void> = {
	untouched: () => undefined,
	refreshed: (s) =>
		applyConnectionData(s, 1, { columns: RATES.columns, rows: [...RATES.rows, ['CHF', 0.94]] }),
	'one-row': (s) => applyConnectionData(s, 1, { columns: RATES.columns, rows: [['USD', 1.2]] }),
	totals: (s, table) => s.updateTable(1, table, { totalsRow: true }),
	'no-header': (s, table) => s.updateTable(1, table, { headerRow: false }),
	renamed: (s, table) => s.updateTable(1, table, { name: 'Renamed' }),
	taller: (s, table) => s.resizeTable(1, table, parseRange('A1:B6')!),
	wider: (s, table) => s.resizeTable(1, table, parseRange('A1:C3')!),
	'column-before': (s) => s.insertColumns(1, 0, 1),
	'column-inside': (s) => s.insertColumns(1, 1, 1),
	'column-gone': (s) => s.deleteColumns(1, 1, 1),
	'rows-inside': (s) => s.insertRows(1, 2, 2),
	'rows-above': (s) => s.insertRows(1, 0, 2),
	'sheet-renamed': (s) => s.renameSheet(1, "Today's rates"),
	'sheet-copied': (s) => void s.duplicateSheet(1),
	'to-range': (s, table) => s.convertTableToRange(1, table),
	'connection-gone': (s) => void deleteConnection(s, 1),
	'connection-then-table-gone': (s, table) => {
		deleteConnection(s, 1);
		s.convertTableToRange(1, table);
	},
	'connection-then-sheet-gone': (s) => {
		deleteConnection(s, 1);
		s.deleteSheet(1);
	},
};

/** Edits of the cells a text query fills (A1:B3 of the only sheet), its connection being 1. */
const CELL_EDITS: Record<string, (s: EditSession) => void> = {
	untouched: () => undefined,
	refreshed: (s) =>
		applyConnectionData(s, 1, {
			columns: ['Name', 'Age'],
			rows: [
				['Ann', 31],
				['Bob', 42],
				['Cy', 5],
			],
		}),
	'cells-gone': (s) => s.deleteRows(0, 0, 3),
	'column-gone': (s) => s.deleteColumns(0, 0, 1),
	'sheet-copied': (s) => void s.duplicateSheet(0),
	'connection-gone': (s) => void deleteConnection(s, 1),
	'connection-then-cells-gone': (s) => {
		deleteConnection(s, 1);
		s.deleteRows(0, 0, 3);
	},
};

async function editedCells(fixtures: string, edit: (s: EditSession) => void) {
	const wb = await loadXlsx(readFileSync(join(fixtures, 'excel-connection-text-query.xlsx')));
	edit(createEditSession(wb));
	return wb;
}

async function edited(fixtures: string, edit: (s: EditSession, table: string) => void) {
	const wb = await loadXlsx(readFileSync(join(fixtures, 'excel-query-table.xlsx')));
	edit(createEditSession(wb), wb.sheets[1]!.tables[0]!.name);
	return wb;
}

export const queryBuilds = (fixtures: string): Build[] => [
	...(['plain', 'source', 'grown', 'deleted', 'two', 'column', 'all-gone'] as const).map(
		(kind): Build => [`host-query-${kind}.xlsx`, () => hostQuery(kind)],
	),
	...Object.entries(EDITS).map(([name, edit]): Build => [
		`query-table-${name}.xlsx`,
		() => edited(fixtures, edit),
	]),
	...Object.entries(CELL_EDITS).map(([name, edit]): Build => [
		`query-cells-${name}.xlsx`,
		() => editedCells(fixtures, edit),
	]),
];
