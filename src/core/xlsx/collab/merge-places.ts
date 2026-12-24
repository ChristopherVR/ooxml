// The places of a sheet that a changed formula, rule, table, drawing or other object names.
import { snapshotEqual } from '../../collab/merge-values';
import { safeTokens } from '../formula/transform';
import type { Span } from './merge-lines';
import { isRecord } from './schema';

/** A place that a version changed or refers to. */
export interface Touch {
	sheet: string;
	rows?: Span;
	cols?: Span;
	/** The other version changed this place too, which the merge settles or reports itself. */
	isShared?: boolean;
	/** Both versions have the same there. */
	isSame?: boolean;
}
/** Excel's limit for a formula; longer texts (embedded data) are none. */
const MAX_FORMULA = 8_192;

/** The cells, rows and columns that a formula names. */
export function references(formula: string, sheet: string, sheets: readonly string[]): Touch[] {
	if (formula.length > MAX_FORMULA) return [];
	return (safeTokens(formula) ?? []).flatMap(({ kind, ref, prefix }) => {
		if (kind !== 'ref' || !ref || prefix?.book !== undefined) return [];
		const { start, end } = ref;
		const span = (a: number, b: number): Span => [Math.min(a, b), Math.max(a, b)];
		const place = {
			...(ref.kind !== 'cols' && { rows: span(start.row, end.row) }),
			...(ref.kind !== 'rows' && { cols: span(start.col, end.col) }),
		};
		// A reference through several sheets can be to any of them.
		const names = prefix?.sheet2 === undefined ? [prefix?.sheet ?? sheet] : sheets;
		return names.map((name) => ({ ...place, sheet: name }));
	});
}

/** The items of a list or value that only one of two versions has. */
export function differences(before: unknown, after: unknown): unknown[] {
	if (snapshotEqual(before, after)) return [];
	if (before instanceof Map && after instanceof Map) return differences([...before], [...after]);
	if (!Array.isArray(before) || !Array.isArray(after)) return [before, after];
	const keyOf = (item: unknown) =>
		JSON.stringify(item, (_key, value: unknown) => (value instanceof Map ? [...value] : value));
	const [old, now] = [new Set(before.map(keyOf)), new Set(after.map(keyOf))];
	return [
		...before.filter((item) => !now.has(keyOf(item))),
		...after.filter((item) => !old.has(keyOf(item))),
	];
}

const isAddress = (value: unknown): value is { row: number; col: number } =>
	isRecord(value) && typeof value.row === 'number' && typeof value.col === 'number';

/** Every place that a rule, table, drawing, link or other object of a sheet names. */
export function placesIn(value: unknown, sheet: string, sheets: readonly string[]): Touch[] {
	if (typeof value === 'string') {
		if (!value.startsWith('<')) return references(value, sheet, sheets);
		const breaks = [...value.matchAll(/<(?:\w+:)?brk\b[^>]*?\bid="(\d+)"/gu)].map(
			([, line]): Span => [Number(line), Number(line)],
		);
		return [
			...breaks.map((line) => ({ sheet, [value.includes('colBreaks') ? 'cols' : 'rows']: line })),
			...value.split(/["<>\s]+/u).flatMap((part) => references(part, sheet, sheets)),
		];
	}
	if (value instanceof Map) return placesIn([...value.values()], sheet, sheets);
	if (Array.isArray(value)) return value.flatMap((item) => placesIn(item, sheet, sheets));
	if (!isRecord(value)) return [];
	const { start, end } = value;
	if (isAddress(start) && isAddress(end))
		return [{ sheet, rows: [start.row, end.row], cols: [start.col, end.col] }];
	const own: Touch[] = isAddress(value)
		? [{ sheet, rows: [value.row, value.row], cols: [value.col, value.col] }]
		: [];
	return own.concat(Object.values(value).flatMap((item) => placesIn(item, sheet, sheets)));
}
