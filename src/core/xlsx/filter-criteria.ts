// Evaluation of one AutoFilter column's criteria (ECMA-376 18.3.2): value checklist with date
// groups, custom conditions, top 10, dynamic, colour and icon filters.
import { getCell } from './cells';
import { shownConditionalFormats } from './conditional-extensions';
import { showsIconSet } from './conditional-icons';
import { filterText, trimFilterText } from './display-text';
import { inDateGroup, inDynamicPeriod, todaySerial } from './filter-dynamic';
import { compileWildcard } from './formula/functions/wildcard';
import { compareText } from './formula/text-compare';
import { resolveColor } from './layout/colors';
import { SOLID, fillMatches, fontMatches } from './color-match';
import type { ConditionalFormatResult } from './layout/types';
import {
	type AutoFilter,
	type AutoFilterColumn,
	type Cell,
	type CustomFilterCondition,
	isCellError,
	isErrorCode,
	type Workbook,
	type Worksheet,
} from './model';
import { dateTimeParts } from './numfmt/format';
import { styleAt } from './styles';

export interface FilterEvalOptions {
	/** Today's date serial for date filters; defaults to the local clock. */
	today?: number;
	/** Conditional-format result of a cell, so colour and icon filters see CF output too. */
	formatAt?: (row: number, col: number) => ConditionalFormatResult | undefined;
}

type RowTest = (row: number) => boolean;

const numeric = (cell: Cell | undefined): number | undefined =>
	typeof cell?.value === 'number' ? cell.value : undefined;

/**
 * The wildcard test of an `equal` or `notEqual` operand, or `undefined` when it has none (`*`,
 * `?`, or `~` before a character). It matches with `compileWildcard`, the backtracking-free matcher
 * the worksheet functions use: a regular expression built from repeated `*` backtracked
 * exponentially on a long cell text, and the loader runs the criteria on a filter's hidden rows.
 */
function wildcardTest(pattern: string): ((text: string) => boolean) | undefined {
	let wild = false;
	let trailingTilde = false;
	for (let i = 0; i < pattern.length; i++) {
		const ch = pattern[i];
		if (ch === '~' && i + 1 < pattern.length) {
			wild = true;
			i++;
		} else if (ch === '*' || ch === '?') wild = true;
		else if (ch === '~') trailingTilde = true;
	}
	if (!wild) return undefined;
	// A last `~` that escapes nothing is a literal `~` here (the worksheet functions drop it).
	const matcher = compileWildcard(trailingTilde ? `${pattern}~` : pattern);
	return (text) => matcher.test(text);
}

/**
 * How a cell compares with an operand, or `undefined` when the two are of different types: Excel 16
 * compares numbers with numbers, texts with texts and logicals with logicals only, so `> 10` never
 * shows a text (measured, `behaviour-excel.test.ts`).
 */
function comparison(
	operand: string,
	wild: ReturnType<typeof wildcardTest>,
): (value: Cell['value']) => number | undefined {
	// A pattern only says whether a text matches: every other text counts as greater (measured).
	if (wild)
		return (value) =>
			typeof value === 'string' ? (wild(trimFilterText(value)) ? 0 : 1) : undefined;
	// `Number` alone would take the text `0x10` for 16.
	const number = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(operand.trim())
		? Number(operand)
		: undefined;
	if (number !== undefined)
		return (value) => (typeof value === 'number' ? value - number : undefined);
	const logical = /^(?:true|false)$/i.test(operand) ? operand.toLowerCase() === 'true' : undefined;
	if (logical !== undefined)
		return (value) => (typeof value === 'boolean' ? Number(value) - Number(logical) : undefined);
	return (value) => (typeof value === 'string' ? compareText(value, operand) : undefined);
}

function conditionTest(
	workbook: Workbook,
	condition: CustomFilterCondition,
): (cell: Cell | undefined) => boolean {
	const { operator, value: operand } = condition;
	const wild = wildcardTest(operand);
	if (!wild && (operator === 'equal' || operator === 'notEqual')) {
		// Excel writes an empty string for blanks and a single space for nonblanks.
		// Both use the displayed text, including a number hidden by its format.
		if (/^ *$/.test(operand))
			return (cell) => (filterText(workbook, cell) === '') === (operator === 'equal');
		// A literal matches what the cell shows. For example, 10.01 shown as 10
		// matches "10", while 10 shown as 10.00 does not.
		if (operator === 'equal')
			return (cell) => compareText(filterText(workbook, cell), operand) === 0;
		// <> compares typed values, so <>#N/A keeps a text reading "#N/A".
		const error = operand.toUpperCase();
		if (isErrorCode(error))
			return (cell) => !isCellError(cell?.value) || cell.value.error !== error;
	}
	const order = comparison(operand, wild);
	return (cell) => {
		const cmp = order(cell?.value ?? null);
		if (operator === 'equal') return cmp === 0;
		if (operator === 'notEqual') return cmp !== 0;
		if (cmp === undefined) return false;
		switch (operator) {
			case 'lessThan':
				return cmp < 0;
			case 'lessThanOrEqual':
				return cmp <= 0;
			case 'greaterThan':
				return cmp > 0;
			case 'greaterThanOrEqual':
				return cmp >= 0;
		}
	};
}

export { SOLID };

/** The `#RRGGBB` fill of a cell (conditional format included), or `undefined` for no fill. */
export function cellFillColor(
	workbook: Workbook,
	cell: Cell | undefined,
	cf?: ConditionalFormatResult,
): string | undefined {
	const fromCf = SOLID(cf?.style?.fill);
	if (fromCf) return resolveColor(fromCf, workbook.theme)?.toUpperCase();
	if (cf?.colorScale) return cf.colorScale.toUpperCase();
	const fill = styleAt(workbook, cell?.styleId).fill;
	return resolveColor(SOLID(fill), workbook.theme)?.toUpperCase();
}

/** The `#RRGGBB` font colour of a cell (conditional format included); automatic is black. */
export function cellFontColor(
	workbook: Workbook,
	cell: Cell | undefined,
	cf?: ConditionalFormatResult,
): string {
	const color = cf?.style?.font?.color ?? styleAt(workbook, cell?.styleId).font.color;
	return (resolveColor(color, workbook.theme, '#000000') ?? '#000000').toUpperCase();
}

function colourTest(
	workbook: Workbook,
	column: AutoFilterColumn,
	read: (row: number) => { cell: Cell | undefined; cf: ConditionalFormatResult | undefined },
): RowTest | undefined {
	const color = column.color;
	if (!color?.style) return undefined;
	if (color.cellColor) {
		const want = resolveColor(SOLID(color.style.fill), workbook.theme)?.toUpperCase();
		return (row) => {
			const { cell, cf } = read(row);
			return fillMatches(workbook, cell, cf, want);
		};
	}
	const want = (
		resolveColor(color.style.font?.color, workbook.theme, '#000000') ?? '#000000'
	).toUpperCase();
	return (row) => {
		const { cell, cf } = read(row);
		return fontMatches(workbook, cell, cf, want);
	};
}

/**
 * Builds the visibility test for the data rows of `filter`. Column statistics (top 10 cut-offs,
 * averages) are computed once, so build the test once per pass rather than per row.
 */
export function compileAutoFilter(
	workbook: Workbook,
	sheet: Worksheet,
	filter: AutoFilter,
	options: FilterEvalOptions = {},
): RowTest {
	const { range } = filter;
	const tests: RowTest[] = [];
	const today = options.today ?? todaySerial(workbook.date1904);
	for (const column of filter.columns ?? []) {
		const col = range.start.col + column.offset;
		const cellOf = (row: number) => getCell(sheet, row, col);
		const numbers = (): number[] => {
			const out: number[] = [];
			for (let r = range.start.row + 1; r <= range.end.row; r++) {
				const n = numeric(cellOf(r));
				if (n !== undefined) out.push(n);
			}
			return out;
		};
		if (column.top10) {
			const spec = column.top10;
			const sorted = numbers().sort((a, b) => (spec.top ? b - a : a - b));
			const count = spec.percent
				? Math.max(1, Math.floor((sorted.length * spec.value) / 100))
				: Math.max(1, Math.floor(spec.value));
			const cut = sorted[Math.min(count, sorted.length) - 1];
			tests.push((row) => {
				const n = numeric(cellOf(row));
				return n !== undefined && cut !== undefined && (spec.top ? n >= cut : n <= cut);
			});
		} else if (column.custom?.conditions.length) {
			const parts = column.custom.conditions.slice(0, 2).map((c) => conditionTest(workbook, c));
			const and = !!column.custom.and;
			tests.push((row) => {
				const cell = cellOf(row);
				return and ? parts.every((t) => t(cell)) : parts.some((t) => t(cell));
			});
		} else if (column.dynamic) {
			const { type } = column.dynamic;
			if (type === 'aboveAverage' || type === 'belowAverage') {
				const all = numbers();
				const avg = all.length ? all.reduce((a, b) => a + b, 0) / all.length : 0;
				tests.push((row) => {
					const n = numeric(cellOf(row));
					return n !== undefined && (type === 'aboveAverage' ? n > avg : n < avg);
				});
			} else if (type !== 'null')
				tests.push((row) => {
					const n = numeric(cellOf(row));
					return n !== undefined && inDynamicPeriod(type, n, today, workbook.date1904);
				});
		} else if (column.color) {
			const test = colourTest(workbook, column, (row) => ({
				cell: cellOf(row),
				cf: options.formatAt?.(row, col),
			}));
			if (test) tests.push(test);
		} else if (column.icon) {
			const { iconSet, iconId } = column.icon;
			// A set no modelled rule shows says nothing about the rows.
			if (
				options.formatAt &&
				(iconId === undefined || showsIconSet(shownConditionalFormats(sheet), iconSet))
			)
				tests.push((row) => {
					const icon = options.formatAt?.(row, col)?.icon;
					return iconId === undefined ? !icon : icon?.set === iconSet && icon.index === iconId;
				});
		} else if (column.values || column.blank || column.dateGroups?.length) {
			// Excel lists and matches the values whatever their case.
			const values = new Set((column.values ?? []).map((value) => value.toLowerCase()));
			const groups = column.dateGroups ?? [];
			tests.push((row) => {
				const cell = cellOf(row);
				const text = filterText(workbook, cell);
				if (text === '') return !!column.blank;
				if (values.has(text.toLowerCase())) return true;
				const n = numeric(cell);
				if (n === undefined || !groups.length) return false;
				// The same serial shown as General is outside the calendar tree.
				const parts = dateTimeParts(styleAt(workbook, cell?.styleId).numFmt, n);
				return !!parts && groups.some((g) => inDateGroup(g, n, workbook.date1904));
			});
		}
	}
	return (row) => tests.every((test) => test(row));
}

/**
 * Whether the file alone cannot tell which rows `filter` hides: icons, and a colour without its
 * format, need the conditional formats or say nothing. A hidden row counts as hidden by the filter
 * then, so that clearing it shows the row again.
 */
export const filterUnjudged = (filter: AutoFilter): boolean =>
	!!filter.columns?.some(({ icon, color }) => icon || (color && !color.style));

/** Whether a data row passes every column criterion of the filter. */
export function rowMatchesFilter(
	workbook: Workbook,
	sheet: Worksheet,
	row: number,
	filter: AutoFilter,
	options?: FilterEvalOptions,
): boolean {
	return compileAutoFilter(workbook, sheet, filter, options)(row);
}
