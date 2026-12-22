import { getCell } from '../cells';
import { pivotSourceRange } from './source';
import { isoToSerial, serialToIso } from './iso-dates';
import type { PivotDateFormat, PivotTable, Workbook } from '../model';
import { isDateFormat } from '../numfmt/index';
import { styleAt } from '../styles';

export { isoToSerial, serialToIso };

/**
 * Source columns that hold only dates (numbers shown with a date format, no blanks), which a
 * timeline can filter. `skip` names fields that stay ordinary (those on an axis or measuring).
 */
export function pivotDateColumns(
	workbook: Workbook,
	sheet: number,
	source: string,
	fields: readonly string[],
	skip: ReadonlySet<string>,
	records?: PivotTable['records'],
): string[] {
	const data = pivotSourceRange(workbook, sheet, source);
	const ws = workbook.sheets[data.sheet]!;
	const { start, end } = data.range;
	const sourceRows = end.row - start.row;
	if (records && records.length > sourceRows) return [];
	const rows = records?.length ?? sourceRows;
	const dates: string[] = [];
	fields.forEach((name, index) => {
		if (skip.has(name)) return;
		const col = start.col + index;
		for (let at = 0; at < rows; at++) {
			const cell = getCell(ws, start.row + 1 + at, col);
			const value = records ? records[at]?.[index] : cell?.value;
			if (
				typeof value !== 'number' ||
				value < 1 ||
				!isDateFormat(styleAt(workbook, cell?.styleId).numFmt ?? 'General')
			)
				return;
		}
		if (rows) dates.push(name);
	});
	return dates;
}

/** Cache date typing follows the source, including fields placed in the report filter. */
export function pivotDateFieldsOf(
	workbook: Workbook,
	sheet: number,
	pivot: Pick<PivotTable, 'source' | 'fields'>,
): string[] {
	return pivotDateColumns(workbook, sheet, pivot.source, pivot.fields, new Set());
}

/** The short date format, `numFmtId` 14, which date fields use unless they name another. */
export const DEFAULT_DATE_FORMAT = 'm/d/yyyy';

/** The number format of a date field's items: its own, else the short date. */
export const pivotDateFormat = (pivot: Pick<PivotTable, 'dateFormats'>, field: string): string =>
	pivot.dateFormats?.find((entry) => entry.field === field)?.numberFormat ?? DEFAULT_DATE_FORMAT;

/** The `numFmtId` of a date field's format: 14 for the short date, else the workbook's id. */
export function pivotDateFormatId(
	pivot: Pick<PivotTable, 'dateFormats'>,
	field: string,
	numberFormatId?: (code: string) => number,
): number {
	const code = pivotDateFormat(pivot, field);
	return code === DEFAULT_DATE_FORMAT || !numberFormatId ? 14 : numberFormatId(code);
}

/**
 * The formats of date fields from their source columns' first data cells, as Excel's cache
 * takes them; the short date format is left implicit.
 */
export function pivotSourceDateFormats(
	workbook: Workbook,
	sheet: number,
	source: string,
	fields: readonly string[],
	dateFields: readonly string[],
): PivotDateFormat[] {
	const data = pivotSourceRange(workbook, sheet, source);
	const ws = workbook.sheets[data.sheet]!;
	const formats: PivotDateFormat[] = [];
	for (const name of dateFields) {
		const col = data.range.start.col + fields.indexOf(name);
		const cell = getCell(ws, data.range.start.row + 1, col);
		const code = styleAt(workbook, cell?.styleId).numFmt;
		if (code && code !== DEFAULT_DATE_FORMAT && isDateFormat(code))
			formats.push({ field: name, numberFormat: code });
	}
	return formats;
}

/** The dates of the given fields rounded to the second, which is all the pivot cache keeps. */
export function roundDateRecords(
	pivot: Pick<PivotTable, 'fields' | 'records' | 'pageFilter'>,
	dateFields: readonly string[],
	date1904: boolean,
): void {
	const indices = dateFields.map((name) => pivot.fields.indexOf(name)).filter((i) => i >= 0);
	if (!indices.length) return;
	const page = pivot.pageFilter;
	if (page && dateFields.includes(page.field) && typeof page.item === 'number')
		pivot.pageFilter = {
			...page,
			item: isoToSerial(serialToIso(page.item, date1904), date1904) ?? page.item,
		};
	pivot.records = pivot.records.map((record) => {
		const next = [...record];
		for (const index of indices) {
			const value = next[index];
			if (typeof value === 'number' && !Number.isInteger(value))
				next[index] = isoToSerial(serialToIso(value, date1904), date1904) ?? value;
		}
		return next;
	});
}

/** Date columns for grouping, using cached values and the source column's cell formats. */
export function pivotGroupableDateFields(
	workbook: Workbook,
	sheet: number,
	pivot: Pick<PivotTable, 'source' | 'fields' | 'pageFilter' | 'valueField' | 'additionalValues'> &
		Partial<Pick<PivotTable, 'records'>>,
): string[] {
	const skip = new Set<string>(
		[
			pivot.pageFilter?.field,
			pivot.valueField,
			...(pivot.additionalValues ?? []).map((measure) => measure.field),
		].filter((name): name is string => !!name),
	);
	return pivotDateColumns(workbook, sheet, pivot.source, pivot.fields, skip, pivot.records);
}
