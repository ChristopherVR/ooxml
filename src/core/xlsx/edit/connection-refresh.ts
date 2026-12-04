// Refresh: writes the table a host data provider returned into the query table's range the way
// Excel refills a query table (header row, formatting of the first data row kept for new rows,
// formulas of adjacent columns filled down, leftover cells cleared). The provider's data is
// untrusted: it is bounded in rows, columns, cells and text length, and only ever becomes values.
import { columnLabel, formatRange, type CellRange } from '../address';
import { deleteCell, getCell, putCell } from '../cells';
import { translateFormula } from '../formula/transform';
import type { Cell, CellValue, Workbook } from '../model';
import { queryTargets, type QueryTarget } from '../links/query-targets';
import type { ConnectionRefreshResult } from '../../embedding/data-sources';
import type { EditContext } from './context';

/** Bounds on what one refresh may write. */
export const REFRESH_MAX_ROWS = 1_000_000;
export const REFRESH_MAX_COLUMNS = 1_000;
export const REFRESH_MAX_CELLS = 2_000_000;
export const REFRESH_MAX_TEXT = 32_767;

export class RefreshError extends Error {
	constructor(
		readonly reason: 'blocked' | 'disabled' | 'empty' | 'width',
		message: string,
		/** The first cell the data would have overwritten (`blocked`). */
		readonly cell?: string,
	) {
		super(message);
	}
}

export interface RefreshOutcome {
	rows: number;
	columns: number;
	/** The provider returned more than the bounds allow; the rest was cut. */
	truncated: boolean;
	range: CellRange;
}

const clean = (value: unknown): CellValue => {
	if (typeof value === 'number') return Number.isFinite(value) ? value : null;
	if (typeof value === 'string') return value.slice(0, REFRESH_MAX_TEXT);
	return typeof value === 'boolean' ? value : null;
};

/** Bounded copy of the provider's table: headers as text, rows as plain values. */
function bounded(result: ConnectionRefreshResult): {
	headers: string[] | undefined;
	rows: CellValue[][];
	truncated: boolean;
} {
	let truncated = false;
	const width = Math.max(
		result.columns?.length ?? 0,
		...result.rows.slice(0, 1000).map((r) => r.length),
	);
	const columns = Math.min(width, REFRESH_MAX_COLUMNS);
	if (width > columns) truncated = true;
	const headers = result.columns
		? Array.from({ length: columns }, (_, i) => String(result.columns?.[i] ?? '').slice(0, 255))
		: undefined;
	const rows: CellValue[][] = [];
	let cells = 0;
	for (const row of result.rows) {
		if (rows.length >= REFRESH_MAX_ROWS || cells + columns > REFRESH_MAX_CELLS) {
			truncated = true;
			break;
		}
		if (row.length > columns) truncated = true;
		rows.push(Array.from({ length: columns }, (_, c) => clean(row[c])));
		cells += columns;
	}
	return { headers, rows, truncated };
}

const within = (range: CellRange, row: number, col: number): boolean =>
	row >= range.start.row && row <= range.end.row && col >= range.start.col && col <= range.end.col;

/** Header texts as Excel names them: empty ones become ColumnN, repeats get a number. */
export function headerNames(names: readonly string[]): string[] {
	const used = new Set<string>();
	return names.map((raw, i) => {
		const base = raw.trim() ? raw : `Column${i + 1}`;
		let name = base;
		for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base}${n}`;
		used.add(name.toLowerCase());
		return name;
	});
}

/** Everything a refresh will write, decided before any cell is touched. */
interface Plan {
	target: QueryTarget;
	next: CellRange;
	/** The header row to write; undefined keeps the existing one (or there is none). */
	headers: string[] | undefined;
	/** Header names the table gets (the existing ones when the provider sent none). */
	names: string[] | undefined;
	hasHeaderRow: boolean;
	rows: CellValue[][];
	truncated: boolean;
}

/**
 * Checks `result` against `target` and decides what to write. Throws `RefreshError('blocked')`
 * when the new data would run into cells outside the query table that hold something (Excel
 * asks to insert cells; this editor does not move other data, so the host or user makes room
 * first) and `RefreshError('width')` when the column count differs, which would leave the saved
 * query table fields out of step with the sheet.
 */
function plan(workbook: Workbook, target: QueryTarget, result: ConnectionRefreshResult): Plan {
	if (target.disabled) throw new RefreshError('disabled', 'This query table cannot be refreshed.');
	const data = bounded(result);
	const sheet = workbook.sheets[target.sheet];
	if (!sheet) throw new RangeError(`No sheet at index ${target.sheet}`);
	const old = target.range;
	const oldWidth = old.end.col - old.start.col + 1;
	const width = data.headers?.length ?? data.rows[0]?.length ?? 0;
	if (data.rows.length === 0 && !data.headers)
		throw new RefreshError('empty', 'The connection returned no data.');
	if (width !== oldWidth)
		throw new RefreshError(
			'width',
			'The data has a different number of columns than the query table, which this editor cannot change.',
		);
	const hasHeaderRow = target.headers;
	const existing = Array.from({ length: oldWidth }, (_, i) => {
		const value = getCell(sheet, old.start.row, old.start.col + i)?.value;
		return typeof value === 'string' ? value : value == null ? '' : String(value);
	});
	const headers = hasHeaderRow && data.headers ? headerNames(data.headers) : undefined;
	const names = hasHeaderRow ? (headers ?? headerNames(existing)) : undefined;
	const total = (hasHeaderRow ? 1 : 0) + data.rows.length;
	const next: CellRange = {
		start: old.start,
		end: { row: old.start.row + Math.max(total, 1) - 1, col: old.end.col },
	};
	for (let row = next.start.row; row <= next.end.row; row++)
		for (let col = next.start.col; col <= next.end.col; col++) {
			if (within(old, row, col)) continue;
			const cell = getCell(sheet, row, col);
			if (cell && (cell.value !== null || cell.formula !== undefined))
				throw new RefreshError(
					'blocked',
					'The refreshed data would overwrite cells outside the query table. Make room below or to the right of the table and refresh again.',
					`${columnLabel(col)}${row + 1}`,
				);
		}
	return { target, next, headers, names, hasHeaderRow, rows: data.rows, truncated: data.truncated };
}

/** Writes a checked plan; the caller runs it as an undo step. */
function write(workbook: Workbook, p: Plan): RefreshOutcome {
	const { target, next } = p;
	const sheet = workbook.sheets[target.sheet];
	if (!sheet) throw new RangeError(`No sheet at index ${target.sheet}`);
	const old = target.range;
	const headerStyle = new Map<number, number | undefined>();
	const dataStyle = new Map<number, number | undefined>();
	const firstData = old.start.row + (target.headers ? 1 : 0);
	for (let col = old.start.col; col <= old.end.col; col++) {
		headerStyle.set(col, getCell(sheet, old.start.row, col)?.styleId);
		dataStyle.set(col, getCell(sheet, Math.min(firstData, old.end.row), col)?.styleId);
	}
	const formulaColumns: { col: number; formula: string; style: number | undefined }[] = [];
	if (target.fillFormulas)
		for (let col = old.end.col + 1; ; col++) {
			const cell = getCell(sheet, Math.min(firstData, old.end.row), col);
			if (!cell?.formula) break;
			formulaColumns.push({ col, formula: cell.formula, style: cell.styleId });
		}
	const put = (row: number, col: number, value: CellValue, style: number | undefined) => {
		const existing = getCell(sheet, row, col);
		const cell: Cell = { value };
		const styleId = existing ? existing.styleId : target.preserveFormatting ? style : undefined;
		if (styleId) cell.styleId = styleId;
		putCell(sheet, row, col, cell);
	};
	let row = next.start.row;
	if (p.hasHeaderRow) {
		if (p.headers)
			p.headers.forEach((name, i) =>
				put(row, next.start.col + i, name, headerStyle.get(next.start.col + i)),
			);
		row++;
	}
	for (const values of p.rows) {
		values.forEach((value, i) => {
			const col = next.start.col + i;
			put(row, col, value, dataStyle.get(col) ?? dataStyle.get(old.end.col));
		});
		row++;
	}
	// Cells of the old range the new data no longer covers are emptied (their formats stay).
	for (let r = old.start.row; r <= old.end.row; r++)
		for (let c = old.start.col; c <= old.end.col; c++) {
			if (within(next, r, c)) continue;
			const cell = getCell(sheet, r, c);
			if (!cell) continue;
			if (cell.styleId) putCell(sheet, r, c, { value: null, styleId: cell.styleId });
			else deleteCell(sheet, r, c);
		}
	// Formulas beside the table follow the new last row.
	for (const fill of formulaColumns)
		for (let r = old.end.row + 1; r <= next.end.row; r++) {
			const cell: Cell = {
				value: null,
				formula: translateFormula(fill.formula, r - Math.min(firstData, old.end.row), 0),
			};
			if (fill.style) cell.styleId = fill.style;
			putCell(sheet, r, fill.col, cell);
		}
	resizeTarget(workbook, target, next, p.names);
	return {
		rows: p.rows.length,
		columns: next.end.col - next.start.col + 1,
		truncated: p.truncated,
		range: next,
	};
}

const SCOPE = (sheet: number) => [{ kind: 'sheet' as const, sheet }, { kind: 'meta' as const }];

/** Refills `target` with `result` as one undo step. */
export function applyQueryResult(
	ctx: EditContext,
	target: QueryTarget,
	result: ConnectionRefreshResult,
): RefreshOutcome {
	const checked = plan(ctx.workbook, target, result);
	return ctx.run('Refresh data', 'cells', SCOPE(target.sheet), () => write(ctx.workbook, checked), {
		structural: true,
	});
}

/** Keeps the table or the hidden name that holds the query's range in step with the new data. */
function resizeTarget(
	workbook: Workbook,
	target: QueryTarget,
	next: CellRange,
	headers: string[] | undefined,
): void {
	const sheet = workbook.sheets[target.sheet];
	const table =
		target.table && sheet?.tables.find((t) => t === target.table || t.id === target.table?.id);
	if (table) {
		table.range = next;
		const names = headers ?? table.columns.map((c) => c.name);
		const width = next.end.col - next.start.col + 1;
		table.columns = Array.from({ length: width }, (_, i) => {
			const existing = table.columns[i];
			const name = names[i] || existing?.name || `Column${i + 1}`;
			return existing ? { ...existing, name } : { name };
		});
		return;
	}
	for (const name of workbook.definedNames) {
		if (name.localSheet !== target.sheet) continue;
		const text = `${formatRange(target.range).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`;
		if (name.formula.endsWith(text)) {
			name.formula = `${name.formula.slice(0, -text.length)}${formatRange(next).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`;
			return;
		}
	}
}

/**
 * Refills every query table that uses connection `id`; returns one outcome per query table. Every
 * table is checked first and all are written as one undo step, so a refusal changes nothing.
 */
export function applyConnectionData(
	ctx: EditContext,
	id: number,
	result: ConnectionRefreshResult,
): RefreshOutcome[] {
	const targets = queryTargets(ctx.workbook, id);
	if (!targets.length)
		throw new RefreshError(
			'empty',
			'No query table uses this connection, so there is nowhere to put the data.',
		);
	const plans = targets.map((target) => plan(ctx.workbook, target, result));
	const sheets = [...new Set(plans.map((p) => p.target.sheet))];
	const scopes = [
		...sheets.map((sheet) => ({ kind: 'sheet' as const, sheet })),
		{ kind: 'meta' as const },
	];
	return ctx.run('Refresh data', 'cells', scopes, () => plans.map((p) => write(ctx.workbook, p)), {
		structural: true,
	});
}
