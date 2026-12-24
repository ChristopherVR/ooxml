// Rows or columns that one version moved are one decision with what lies in and over them.
import type { MergeOverlapStep } from '../../text/merge-overlap';
import { MAX_COL, MAX_ROW, parseAddress, parseRange } from '../address';
import { parseSpanKey } from './lines';
import type { MergeContext } from './merge-bundles';
import { belongsTo, namesSheet, namesWord } from './merge-refs';
import { parseKey, sheetName } from './merge-entries';
import { contentOf, type MovedBlock } from './merge-moves';
import { placesIn } from './merge-places';
import { changedTables, isRenamed, tableNames } from './merge-tables';
import { valuesAt } from './merge-walk';

/**
 * The rows or columns that one version moved, with everything that is in or over them or refers to
 * the sheet. None when only the sheet as a whole can be decided.
 */
export function blockOf(
	context: MergeContext,
	{ sheet, rows, cols }: MovedBlock,
): { keys: string[]; place: MergeOverlapStep[] } | undefined {
	const name = sheetName(context.versions, sheet);
	const [span, kind] = rows ? [rows, 'rows' as const] : [cols!, 'columns' as const];
	const { bySheet, changes, mentions, entries } = context;
	if ((rows && cols) || span[0] === 0) return undefined;
	const axis = rows ? 'row' : 'col';
	let last = span[0];
	const isInside = (key: string): boolean => {
		const { kind: own, name: item } = parseKey(key);
		const at = own === 'cells' || own === 'notes' ? parseAddress(item) : undefined;
		const see = (line: number) => (last = Math.max(last, Math.min(line, span[1])));
		if (at && at[axis] >= span[0] && at[axis] <= span[1]) {
			see(at[axis]);
			return true;
		}
		if (own === 'notes') return false;
		if (own === 'rows' || own === 'cols') {
			if ((own === 'rows') !== (axis === 'row')) return false;
			const [first, end] =
				own === 'rows'
					? [Number(item) - 1, Number(item) - 1]
					: (parseSpanKey(item) ?? [0, MAX_COL]);
			if (end < span[0] || first > span[1]) return false;
			see(end);
			return true;
		}
		if (own === 'merges') {
			const range = parseRange(item);
			return !range || (range.end[axis] >= span[0] && range.start[axis] <= span[1]);
		}
		if (own === 'role' || own === 'ext') return true;
		return valuesAt(entries, key).some((value) =>
			placesIn(value, name, [name]).some((place) => {
				const lines = axis === 'row' ? place.rows : place.cols;
				return !lines || (lines[1] >= span[0] && lines[0] <= span[1]);
			}),
		);
	};
	const keys = (bySheet.get(sheet) ?? []).filter(isInside);
	keys.push(...mentions.naming(changes, namesSheet(name), sheet));
	for (const table of changedTables(context, sheet))
		if (keys.includes(table) && isRenamed(context, table))
			for (const word of tableNames(context, table))
				keys.push(...mentions.naming(changes, namesWord(word), sheet));
	for (const version of context.versions)
		for (const [key, value] of version.entries)
			if (belongsTo(key, sheet) && contentOf(value) !== undefined && !changes.has(key)) {
				const at = parseAddress(parseKey(key).name);
				if (at && at[axis] >= span[0] && at[axis] <= span[1]) last = Math.max(last, at[axis]);
			}
	const max = axis === 'row' ? MAX_ROW : MAX_COL;
	const end = Math.min(last, max);
	return {
		keys: keys.filter((key) => changes.get(key) !== 'same'),
		place: [
			{ kind: 'sheet', name },
			{ kind, number: span[0] + 1, ...(end > span[0] && { to: end + 1 }) },
		],
	};
}
