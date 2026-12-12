import { htmlTableGrid } from '../../text/html-table-grid';
import type { Table, TableCell, TextRun } from '../model';
import type { HtmlMergeContext, HtmlMergeIssue } from './html-content';

export interface TableBuilder {
	table: Table;
	row?: TableCell[] | undefined;
	cell?: TableCell | undefined;
	group: number;
	groups: number[];
	spans: Map<TableCell, number>;
}

export function startRow(builder: TableBuilder): TableCell[] {
	builder.groups.push(builder.group);
	builder.cell = undefined;
	builder.row = [];
	builder.table.rows.push(builder.row);
	return builder.row;
}

/** Emit a w:vMerge continuation with the same gridSpan as the origin.
 * Word tables are limited to 63 columns. Preserve oversized content as
 * paragraphs grouped by row rather than dropping any source cells. */
export function finishTable(
	builder: TableBuilder,
	base: TextRun,
	context: HtmlMergeContext,
	issues: Set<HtmlMergeIssue>,
): Table | undefined {
	const { table, spans, groups } = builder;
	if (!table.rows.some((row) => row.length)) return;
	const grid = htmlTableGrid(
		table.rows,
		(i) => groups[i] ?? 0,
		(cell) => ({ colSpan: cell.gridSpan ?? 1, rowSpan: spans.get(cell) ?? 1 }),
		63,
	);
	const fill = (cell: TableCell) => {
		if (!cell.paragraphs.length)
			cell.paragraphs.push({ type: 'paragraph', id: context.id(), runs: [{ ...base, text: '' }] });
		return cell;
	};
	if (!grid || grid.columns * grid.rows.length > 50_000) {
		issues.add('table-simplified');
		const rows = table.rows.map((row) => [
			fill({ paragraphs: row.flatMap((cell) => cell.paragraphs) }),
		]);
		return { ...table, rows };
	}
	const rows: TableCell[][] = [];
	const merges = new Map<number, { end: number; width: number }>();
	for (const [index, placed] of grid.rows.entries()) {
		const row: TableCell[] = [];
		const starts = new Map(placed.map((item) => [item.column, item]));
		let column = 0;
		while (column < grid.columns) {
			const origin = starts.get(column);
			const merge = merges.get(column);
			let cell: TableCell;
			if (origin) {
				cell = origin.cell;
				if (origin.rowSpan > 1) {
					cell.verticalMerge = 'restart';
					merges.set(column, { end: index + origin.rowSpan, width: origin.colSpan });
				}
			} else if (merge && index < merge.end) {
				cell = { paragraphs: [], verticalMerge: 'continue' };
				if (merge.width > 1) cell.gridSpan = merge.width;
			} else cell = { paragraphs: [] };
			row.push(fill(cell));
			column += cell.gridSpan ?? 1;
		}
		rows.push(row);
	}
	return { ...table, rows };
}
