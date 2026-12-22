// Data > Get Data > From Text/CSV and From Workbook: the rows of a file the user picked become a
// new sheet holding a table. Only values come across (no formulas, macros or links from the file),
// bounded in rows, columns and cells; number formats of each column are kept. The other Get Data
// sources come from the host as a plain table (`importHostTable`).
import type { CellRange } from '../address';
import { usedRange } from '../cells';
import type { CellValue, DataConnection, Table, Workbook } from '../model';
import { hostConnection, saveConnection } from './host-query';
import { bounded, headerNames } from '../edit/query-data';
import type { EditSession } from '../edit/types';
import type { GetDataTable } from '../../embedding/data-sources';
import { nextSheetName, sheetByName, validateSheetName } from '../workbook';

export const GET_DATA_MAX_ROWS = 1_048_575;
export const GET_DATA_MAX_COLUMNS = 16_384;
export const GET_DATA_MAX_CELLS = 4_000_000;

export interface GetDataResult {
	sheet: number;
	table: Table;
	range: CellRange;
	/** The file had more data than the bounds allow. */
	truncated: boolean;
}

export class GetDataError extends Error {}

/** `text` without leading and trailing apostrophes, in linear time. */
function trimQuotes(text: string): string {
	let start = 0;
	let end = text.length;
	while (start < end && text[start] === "'") start++;
	while (end > start && text[end - 1] === "'") end--;
	return text.slice(start, end);
}

/** A valid, unused sheet name close to `wanted`. */
function sheetNameFor(workbook: Workbook, wanted: string): string {
	const base = trimQuotes(wanted.replace(/[/?*[\]:]/g, ' '))
		.trim()
		.slice(0, 28);
	for (const candidate of [base, ...Array.from({ length: 99 }, (_, i) => `${base} ${i + 2}`)])
		if (
			candidate &&
			!validateSheetName(workbook, candidate.slice(0, 31)) &&
			!sheetByName(workbook, candidate)
		)
			return candidate.slice(0, 31);
	return nextSheetName(workbook);
}

/** The used range of `source` (its first non-empty sheet unless `sheetIndex` picks one). */
export function importableSheet(source: Workbook, sheetIndex?: number): number {
	if (sheetIndex !== undefined) return sheetIndex;
	const first = source.sheets.findIndex((s) => usedRange(s));
	return first < 0 ? 0 : first;
}

/**
 * Adds a sheet named after the source sheet and fills it with the source's used range as a
 * table (the first row is the header row). One undo step. Throws when the sheet is empty.
 */
export function importAsTable(
	session: EditSession,
	source: Workbook,
	options: { sheet?: number; name?: string } = {},
): GetDataResult {
	const index = importableSheet(source, options.sheet);
	const from = source.sheets[index];
	const used = from && usedRange(from);
	if (!from || !used) throw new GetDataError('The file has no data to import.');
	const rows = Math.min(used.end.row - used.start.row + 1, GET_DATA_MAX_ROWS);
	let columns = Math.min(used.end.col - used.start.col + 1, GET_DATA_MAX_COLUMNS);
	let truncated =
		rows < used.end.row - used.start.row + 1 || columns < used.end.col - used.start.col + 1;
	const rowLimit = Math.max(1, Math.floor(GET_DATA_MAX_CELLS / columns));
	const kept = Math.min(rows, rowLimit);
	if (kept < rows) truncated = true;
	columns = Math.max(1, columns);
	const grid: CellValue[][] = [];
	for (let r = 0; r < kept; r++) {
		const line = from.rows.get(used.start.row + r);
		grid.push(
			Array.from({ length: columns }, (_, c) => {
				const value = line?.get(used.start.col + c)?.value ?? null;
				return typeof value === 'object' && value !== null ? null : value;
			}),
		);
	}
	const formats = Array.from({ length: columns }, (_, c) => {
		const style = from.rows.get(used.start.row + 1)?.get(used.start.col + c)?.styleId;
		return style ? source.styles[style]?.numFmt : undefined;
	});
	return addTableSheet(session, options.name ?? from.name, grid, truncated, formats);
}

/**
 * Adds a sheet holding a table a host's `getData` provider returned. The provider's rows are
 * untrusted: they are bounded like a refresh and only ever become values. One undo step.
 */
export function importHostTable(session: EditSession, data: GetDataTable): GetDataResult {
	if (!Array.isArray(data.rows) || (data.columns && !Array.isArray(data.columns)))
		throw new GetDataError('The source returned no data.');
	const { headers, rows, truncated } = bounded(data);
	const width = headers?.length ?? rows[0]?.length ?? 0;
	if (!width) throw new GetDataError('The source returned no data.');
	const names = headerNames(headers ?? Array.from({ length: width }, () => ''));
	const name = typeof data.name === 'string' ? data.name.slice(0, 255) : '';
	// A table keeps at least one data row, as Excel's does.
	const body = rows.length ? rows : [names.map(() => null)];
	const connection = data.connection && hostConnection(session.workbook, data.connection);
	return addTableSheet(session, name, [names, ...body], truncated, [], connection);
}

/** The new sheet with `grid` as a table (its first row is the header row), as one undo step. */
function addTableSheet(
	session: EditSession,
	wanted: string,
	grid: CellValue[][],
	truncated: boolean,
	formats: readonly (string | undefined)[] = [],
	connection?: DataConnection,
): GetDataResult {
	const last = grid.length - 1;
	const range: CellRange = {
		start: { row: 0, col: 0 },
		end: { row: last, col: (grid[0]?.length ?? 1) - 1 },
	};
	let result: GetDataResult | undefined;
	session.batch('Get data', () => {
		const name = sheetNameFor(session.workbook, wanted);
		const sheet = session.addSheet(name);
		session.setRangeValues(sheet, { row: 0, col: 0 }, grid);
		formats.forEach((numFmt, c) => {
			if (numFmt && numFmt !== 'General' && last > 0)
				session.applyStyle(sheet, [{ start: { row: 1, col: c }, end: { row: last, col: c } }], {
					numFmt,
				});
		});
		const table = session.createTable(sheet, range, true);
		if (connection) saveConnection(session, sheet, table, connection);
		result = { sheet, table, range, truncated };
	});
	if (!result) throw new GetDataError('The data could not be imported.');
	return result;
}
