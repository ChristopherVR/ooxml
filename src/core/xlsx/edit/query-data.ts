// The data a host provider returns, bounded before it becomes cells. Get Data loads this with the
// file readers, so it must not reach the editing or formula modules.
import type { ConnectionRefreshResult } from '../../embedding/data-sources';
import type { CellValue } from '../model';
import { uniqueHeaders } from './unique-headers';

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

const clean = (value: unknown): CellValue => {
	if (typeof value === 'number') return Number.isFinite(value) ? value : null;
	if (typeof value === 'string') return value.slice(0, REFRESH_MAX_TEXT);
	return typeof value === 'boolean' ? value : null;
};

/** Bounded copy of the provider's table: headers as text, rows as plain values. */
export function bounded(result: ConnectionRefreshResult): {
	headers: string[] | undefined;
	rows: CellValue[][];
	truncated: boolean;
} {
	let truncated = false;
	let width = result.columns?.length ?? 0;
	// A late wide row can otherwise be silently shortened to the first block's width.
	for (let i = 0; i < Math.min(result.rows.length, REFRESH_MAX_ROWS); i++) {
		const row = result.rows[i];
		if (!Array.isArray(row))
			throw new RefreshError('blocked', 'This query table cannot be refreshed.');
		width = Math.max(width, row.length);
	}
	const columns = Math.min(width, REFRESH_MAX_COLUMNS);
	// A provider is host code: a header can be a number or nothing at all.
	const names =
		result.columns &&
		Array.from({ length: columns }, (_, i) => String(clean(result.columns?.[i]) ?? ''));
	if (width > columns || names?.some((name) => name.length > 255)) truncated = true;
	const headers = names?.map((name) => name.slice(0, 255));
	const rows: CellValue[][] = [];
	let cells = 0;
	for (const row of result.rows) {
		if (rows.length >= REFRESH_MAX_ROWS || cells + columns > REFRESH_MAX_CELLS) {
			truncated = true;
			break;
		}
		if (
			row.length > columns ||
			row
				.slice(0, columns)
				.some(
					(value) =>
						(typeof value === 'string' && value.length > REFRESH_MAX_TEXT) ||
						(typeof value === 'number' && !Number.isFinite(value)),
				)
		)
			truncated = true;
		rows.push(Array.from({ length: columns }, (_, c) => clean(row[c])));
		cells += columns;
	}
	return { headers, rows, truncated };
}

/** Header texts as Excel names them: empty ones become ColumnN, repeats get a number. */
export function headerNames(names: readonly string[]): string[] {
	return uniqueHeaders([...names]);
}
