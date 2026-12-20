import { escapeStructuredColumn } from './formula/structured';

/** Excel's SUBTOTAL function numbers for built-in totals, excluding hidden rows. */
const codes: Record<string, number> = {
	average: 101,
	countNums: 102,
	count: 103,
	max: 104,
	min: 105,
	stdDev: 107,
	sum: 109,
	var: 110,
};

/**
 * The bracketed column of a structured reference. A name of only spaces takes the double-bracket
 * form (`T[[ ]]`): a single `T[ ]` reads as the whole table.
 */
const columnSpecifier = (name: string): string =>
	name !== '' && name.trim() === ''
		? `[[${escapeStructuredColumn(name)}]]`
		: `[${escapeStructuredColumn(name)}]`;

export function subtotalFormula(fn: string, table: string, column: string): string | undefined {
	const code = Object.hasOwn(codes, fn) ? codes[fn] : undefined;
	return code === undefined ? undefined : `SUBTOTAL(${code},${table}${columnSpecifier(column)})`;
}
