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
		readonly reason: 'blocked' | 'disabled' | 'empty',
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

/**
 * Refills `target` with `result`. Throws `RefreshError('blocked')` when the new data would run into
 * cells outside the query table that hold something (Excel asks to insert cells; this editor
 * does not move other data, so the host or user makes room first).
 */
export function applyQueryResult(
	ctx: EditContext,
	target: QueryTarget,
	result: ConnectionRefreshResult,
): RefreshOutcome {
	const { workbook } = ctx;
	if (target.disabled) throw new RefreshError('disabled', 'This query table cannot be refreshed.');
	const data = bounded(result);
	const sheet = workbook.sheets[target.sheet];
	if (!sheet) throw new RangeError(`No sheet at index ${target.sheet}`);
	const old = target.range;
	const hasHeader = target.headers && data.headers !== undefined;
	const width = Math.max(1, data.headers?.length ?? data.rows[0]?.length ?? 0);
	const total = (hasHeader ? 1 : 0) + data.rows.length;
	if (total === 0 || width === 0)
		throw new RefreshError('empty', 'The connection returned no data.');
	const next: CellRange = {
		start: old.start,
		end: { row: old.start.row + total - 1, col: old.start.col + width - 1 },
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
	const scopes = [{ kind: 'sheet' as const, sheet: target.sheet }, { kind: 'meta' as const }];
	ctx.run(
		'Refresh data',
		'cells',
		scopes,
		() => {
			const put = (row: number, col: number, value: CellValue, style: number | undefined) => {
				const existing = getCell(sheet, row, col);
				const cell: Cell = { value };
				const styleId = existing ? existing.styleId : target.preserveFormatting ? style : undefined;
				if (styleId) cell.styleId = styleId;
				putCell(sheet, row, col, cell);
			};
			let row = next.start.row;
			if (hasHeader && data.headers) {
				data.headers.forEach((name, i) =>
					put(row, next.start.col + i, name, headerStyle.get(next.start.col + i)),
				);
				row++;
			}
			for (const values of data.rows) {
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
			resizeTarget(workbook, target, next, data.headers);
		},
		{ structural: true },
	);
	return {
		rows: data.rows.length,
		columns: width,
		truncated: data.truncated,
		range: next,
	};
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

/** Refills every query table that uses connection `id`; returns one outcome per query table. */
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
	return targets.map((target) => applyQueryResult(ctx, target, result));
}
