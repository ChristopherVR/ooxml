// Ranges that cannot lie over each other or over content: merged cells, array formulas and
// tables. Each version is right on its own, so only what both of them changed can clash.
import {
	type CellAddress,
	type CellRange,
	formatAddress,
	parseAddress,
	parseRange,
	rangeContains,
	rangesIntersect,
} from '../address';
import { forEachCell } from '../cells';
import { SpillPlan } from '../write/dynamic-array';
import type { MergeContext } from './merge-bundles';
import { parseKey, sheetKey } from './merge-entries';
import { contentOf } from './merge-moves';
import { type Change, valuesAt } from './merge-walk';
import { isRecord } from './schema';

interface Area {
	kind: 'merge' | 'array' | 'table';
	/** The entry that has it. */
	key: string;
	range: CellRange;
	/** The rows of a table that its definition describes too. */
	rows?: number[];
	change: Change;
}
export interface Clash {
	keys: string[];
	range: CellRange;
	/** The table that the clash is about, when it is one table with its cells. */
	table?: string;
}

/** More pairs than this are not compared; the sheet is decided as a whole then. */
const MAX_PAIRS = 4_000_000;

const isTable = (
	value: unknown,
): value is { range: CellRange; headerRow: boolean; totalsRow: boolean } =>
	isRecord(value) && isRecord(value.range);

/** The rows with the names and the totals of a table. */
export function describedRows(value: unknown): number[] {
	if (!isTable(value)) return [];
	return [
		...(value.headerRow ? [value.range.start.row] : []),
		...(value.totalsRow ? [value.range.end.row] : []),
	];
}

function areasOf(context: MergeContext, keys: readonly string[]): Area[] {
	const out: Area[] = [];
	for (const key of keys) {
		const change = context.changes.get(key)!;
		const { id, kind, name } = parseKey(key);
		if (kind === 'merges') {
			const range = parseRange(name);
			// A range that is no longer merged is in nobody's way.
			if (range && change !== 'same' && !context.entries[0].has(key))
				out.push({ kind: 'merge', key, range, change });
		} else if (kind === 'cells') {
			for (const range of arraysOf(context, id).get(key) ?? [])
				out.push({ kind: 'array', key, range, change });
		} else if (kind === 'tables')
			for (const value of valuesAt(context.entries, key))
				if (isTable(value))
					out.push({ kind: 'table', key, range: value.range, rows: describedRows(value), change });
	}
	return out;
}

const isOther = (a: Change, b: Change) =>
	a === 'both' || b === 'both' || (a !== b && a !== 'same' && b !== 'same');
const union = (a: CellRange, b: CellRange): CellRange => ({
	start: { row: Math.min(a.start.row, b.start.row), col: Math.min(a.start.col, b.start.col) },
	end: { row: Math.max(a.end.row, b.end.row), col: Math.max(a.end.col, b.end.col) },
});

/** The changed cells of a sheet with their places. */
export const changedCells = (keys: readonly string[]): { key: string; at: CellAddress }[] =>
	keys.flatMap((key) => {
		const { kind, name } = parseKey(key);
		const at = kind === 'cells' ? parseAddress(name) : undefined;
		return at ? [{ key, at }] : [];
	});

/** The clashes in a sheet, or none when there are too many ranges to compare. */
export function clashesOf(context: MergeContext, sheet: string): Clash[] | undefined {
	const keys = context.bySheet.get(sheet) ?? [];
	const areas = areasOf(context, keys);
	const cells = changedCells(keys);
	if (areas.length * (areas.length + cells.length) > MAX_PAIRS) return undefined;
	const out: Clash[] = [];
	const holds = ({ key }: { key: string }) =>
		valuesAt(context.entries, key).some((cell) => contentOf(cell) !== undefined);
	for (const [index, area] of areas.entries()) {
		const { kind, key, range, rows, change } = area;
		const isAnchor = (at: CellAddress) =>
			at.row === range.start.row && at.col === range.start.col && kind !== 'table';
		const inside = cells.filter(
			({ at }) => rangeContains(range, at) && !isAnchor(at) && (!rows || rows.includes(at.row)),
		);
		const wrong = inside.filter(
			(cell) => isOther(change, context.changes.get(cell.key)!) && holds(cell),
		);
		if (wrong.length)
			out.push({
				keys: [key, ...inside.map((cell) => cell.key)],
				range,
				...(kind === 'table' && { table: key }),
			});
		for (const other of areas.slice(index + 1))
			if (
				other.key !== key &&
				isOther(change, other.change) &&
				rangesIntersect(range, other.range)
			) {
				const both = union(range, other.range);
				out.push({
					keys: [
						key,
						other.key,
						...cells.filter(({ at }) => rangeContains(both, at)).map((cell) => cell.key),
					],
					range: both,
				});
			}
	}
	return out;
}

/** The entries that an array formula fills in any version, with the whole range; none for others. */
export function arrayAround(context: MergeContext, key: string): Clash | undefined {
	const { id, name } = parseKey(key);
	const at = parseAddress(name);
	if (!at) return undefined;
	let range: CellRange | undefined;
	for (const own of [...arraysOf(context, id).values()].flat())
		if (rangeContains(own, at)) range = range ? union(range, own) : own;
	if (!range) return undefined;
	const keys = changedCells(context.bySheet.get(id) ?? []).filter(({ at: place }) =>
		rangeContains(range, place),
	);
	return { range, keys: keys.map((cell) => cell.key) };
}

const isSingle = ({ start, end }: CellRange) => start.row === end.row && start.col === end.col;
const arrays = new WeakMap<MergeContext, Map<string, Map<string, CellRange[]>>>();
/** The ranges that the array formulas of a sheet fill in any version, by the cell with the formula. */
function arraysOf(context: MergeContext, sheet: string): ReadonlyMap<string, CellRange[]> {
	const sheets = arrays.get(context) ?? new Map<string, Map<string, CellRange[]>>();
	arrays.set(context, sheets);
	const known = sheets.get(sheet);
	if (known) return known;
	const found = new Map<string, CellRange[]>();
	sheets.set(sheet, found);
	const add = (at: CellAddress, range: CellRange) => {
		const key = sheetKey(sheet, 'cells', formatAddress(at));
		found.set(key, [...(found.get(key) ?? []), range]);
	};
	for (const version of context.versions) {
		const own = version.sheets.get(sheet)?.sheet;
		if (!own) continue;
		const plan = new SpillPlan(own);
		forEachCell(own, (cell, row, col) => {
			const range = cell.arrayRange ?? plan.dynamicRange(cell, row, col);
			if (range && !(isSingle(range) && !cell.arrayRange)) add({ row, col }, range);
		});
	}
	return found;
}

/** The table whose names or totals a cell holds, by its entry. */
export function tableAround(context: MergeContext, key: string): string | undefined {
	const { id, name } = parseKey(key);
	const at = parseAddress(name);
	if (!at) return undefined;
	for (const version of context.versions)
		for (const table of version.sheets.get(id)?.sheet.tables ?? [])
			if (rangeContains(table.range, at) && describedRows(table).includes(at.row))
				return sheetKey(id, 'tables', String(table.id));
	return undefined;
}

/** The merged range that hides a cell in any version. */
export function mergeAround(context: MergeContext, key: string): Clash | undefined {
	const { id, name } = parseKey(key);
	const at = parseAddress(name);
	if (!at) return undefined;
	for (const version of context.versions)
		for (const range of version.sheets.get(id)?.sheet.merges ?? [])
			if (rangeContains(range, at) && (at.row !== range.start.row || at.col !== range.start.col)) {
				const own = context.bySheet.get(id) ?? [];
				const merges = own.filter((other) => {
					const { kind, name: text } = parseKey(other);
					const area = kind === 'merges' ? parseRange(text) : undefined;
					return !!area && rangesIntersect(area, range);
				});
				const cells = changedCells(own).filter((cell) => rangeContains(range, cell.at));
				return { range, keys: [...merges, ...cells.map((cell) => cell.key)] };
			}
	return undefined;
}
