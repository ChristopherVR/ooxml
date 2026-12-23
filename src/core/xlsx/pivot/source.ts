import { formatRange, parseRange, quoteSheetName } from '../address';
import { sparklineDataRange } from '../edit/sparkline-ranges';
import type { Workbook } from '../model';

/** An explicit local range or a workbook table's header and body (excluding its totals row). */
export function pivotSourceRange(workbook: Workbook, sheet: number, source: string) {
	const name = source.trim().toLowerCase();
	if (!/[:!$]/.test(name))
		for (const [index, ws] of workbook.sheets.entries()) {
			const table = ws.tables.find(
				(entry) => entry.name.toLowerCase() === name || entry.displayName.toLowerCase() === name,
			);
			if (!table) continue;
			if (!table.headerRow)
				throw new Error('Every PivotTable source column needs a unique, non-empty header.');
			const { start, end } = table.range;
			return {
				sheet: index,
				range: { start, end: { ...end, row: end.row - Number(table.totalsRow) } },
				tableName: table.name,
				source: table.name,
			};
		}
	const range = sparklineDataRange(workbook, sheet, source);
	return {
		...range,
		source: `${quoteSheetName(workbook.sheets[range.sheet]!.name)}!${formatRange(range.range)}`,
	};
}

/**
 * What a cache says of its source. A co-author can delete the sheet or table a report was just made
 * of: the report has its own records and is saved with them, and names what it was made of.
 */
export function pivotSourceReference(
	workbook: Workbook,
	source: string,
): { name: string } | { ref: string; sheet?: string } {
	try {
		const found = pivotSourceRange(workbook, 0, source);
		return found.tableName
			? { name: found.tableName }
			: { ref: formatRange(found.range), sheet: workbook.sheets[found.sheet]!.name };
	} catch {
		const cut = source.lastIndexOf('!');
		const range = parseRange(source.slice(cut + 1));
		if (!range) return { name: source };
		const sheet = source
			.slice(0, Math.max(0, cut))
			.replace(/^'([\s\S]*)'$/, '$1')
			.replaceAll("''", "'");
		return { ref: formatRange(range), ...(sheet && { sheet }) };
	}
}
