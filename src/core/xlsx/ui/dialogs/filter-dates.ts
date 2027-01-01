import { getCell } from '../../cells';
import { filterText } from '../../display-text';
import { customFilter, decodeCondition, type CustomOperator } from '../../filter-menu';
import type { AutoFilter, FilterCriteria, Workbook, Worksheet } from '../../model';
import { dateToSerial, serialToDate } from '../../numfmt/date';
import { dateTimeParts } from '../../numfmt/format';
import { styleAt } from '../../styles';

type Row = { op: CustomOperator; value: string };

/**
 * The date picker edits whole-day serials. A calendar pick is a date group,
 * while an equality beside an ordered comparison is a displayed label.
 */
export function dateFilterEditor(
	workbook: Workbook,
	sheet: Worksheet,
	filter: AutoFilter,
	col: number,
) {
	const { range } = filter;
	const { date1904 } = workbook;
	const column = filter.columns?.find((c) => c.offset === col - range.start.col);
	// Resolve an existing label to its date, or pick the first format showing
	// that day. A text that looks like a date cannot supply its number format.
	function findDate(key: string | number) {
		for (let row = range.start.row + 1; row <= range.end.row; row++) {
			const cell = getCell(sheet, row, col);
			if (typeof cell?.value !== 'number') continue;
			const serial = Math.floor(cell.value);
			if (typeof key === 'number' && key !== serial) continue;
			if (!dateTimeParts(styleAt(workbook, cell.styleId).numFmt, cell.value)?.date) continue;
			const text = filterText(workbook, cell);
			if (typeof key === 'number' || key === text) return { serial, text };
		}
	}

	const rows = (column?.custom?.conditions ?? []).map(decodeCondition);
	for (const row of rows) {
		if (row.op !== 'equals') continue;
		const match = findDate(row.value);
		if (match) row.value = String(match.serial);
	}
	const groups = column?.dateGroups;
	if (
		!rows.length &&
		groups &&
		groups.length <= 2 &&
		!column.values?.length &&
		!column.blank &&
		groups.every((g) => g.grouping === 'day' && g.month && g.day)
	) {
		for (const g of groups) {
			const day = new Date(Date.UTC(g.year, g.month! - 1, g.day));
			rows.push({ op: 'equals', value: String(dateToSerial(day, date1904)) });
		}
	}

	function criteria(entries: Row[], and: boolean): FilterCriteria {
		// An existing literal can name just one of several formats for that day.
		// Confirming it unchanged must not widen it to a whole calendar group.
		if (
			column?.custom &&
			!!column.custom.and === and &&
			entries.length === rows.length &&
			entries.every((entry, i) => entry.op === rows[i]?.op && entry.value === rows[i]?.value)
		)
			return { custom: column.custom };
		if ((!and || entries.length === 1) && entries.every((e) => e.op === 'equals')) {
			const dateGroups = entries.map(({ value }) => {
				const d = serialToDate(Number(value), date1904);
				return {
					grouping: 'day' as const,
					year: d.getUTCFullYear(),
					month: d.getUTCMonth() + 1,
					day: d.getUTCDate(),
				};
			});
			return { dateGroups };
		}
		const conditions = entries.map((entry, i) => {
			if (entry.op !== 'equals') return entry;
			const original = column?.custom?.conditions[i];
			if (original?.operator === 'equal' && rows[i]?.value === entry.value)
				return { ...entry, value: original.value };
			const serial = Number(entry.value);
			const value =
				findDate(serial)?.text ?? serialToDate(serial, date1904).toISOString().slice(0, 10);
			return { ...entry, value };
		});
		return customFilter(conditions, and);
	}
	return { rows, criteria };
}
