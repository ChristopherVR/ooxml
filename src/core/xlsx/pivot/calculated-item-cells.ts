// The cells a calculated item is computed in. Excel 16 computes it where every item of the other row
// and column fields meet, also where the source has no record or the report filter leaves none
// (measured, `excel-pivot-items-rows3-page.xlsx`): those cells show what the formula gives for zeros,
// so an item without data is listed as soon as the report has a calculated item.
import type { CellValue, PivotTable } from '../model';
import { conditionField, pivotConditions } from './condition';
import { pivotValueKey } from './data';
import { dateConditionMatches, isDateCondition } from './date-condition';
import { pivotDateFilters } from './date-filters';
import { applyPivotGroups } from './groups';
import { applyPivotItemFilters } from './item-filters';

/** One cell of the other fields: their items, and the records in it by the item of the own field. */
export interface CalculatedCell {
	values: CellValue[];
	items: Map<string, CellValue[][]>;
}

/** The items of an axis field its own filters show, whether or not the report has records of them. */
function shownItems(cache: PivotTable, field: string): Map<string, CellValue> {
	const [range, ...more] = pivotDateFilters(cache).filter((entry) => entry.field === field);
	const scoped: PivotTable = {
		...cache,
		itemFilters: (cache.itemFilters ?? []).filter((entry) => entry.field === field),
	};
	delete scoped.dateFilter;
	delete scoped.moreDateFilters;
	if (range) scoped.dateFilter = range;
	if (more.length) scoped.moreDateFilters = more;
	let { records } = applyPivotItemFilters(scoped);
	const source = cache.fields.indexOf(field);
	for (const condition of pivotConditions(cache))
		if (isDateCondition(condition) && conditionField(cache, condition) === field)
			records = records.filter((record) => {
				const value = record[source];
				return (
					typeof value === 'number' &&
					dateConditionMatches(condition, value, cache.date1904 ?? false)
				);
			});
	const grouped = applyPivotGroups({ ...cache, records });
	const index = grouped.fields.indexOf(field);
	const items = new Map<string, CellValue>();
	for (const record of grouped.records) {
		const value = record[index] ?? null;
		const key = pivotValueKey(value);
		if (!items.has(key)) items.set(key, value);
	}
	return items;
}

/**
 * Every cell of `fields` (the axis fields besides the calculated item's own), with the records of
 * `pivot` in it. Undefined when there are more than `limit`.
 */
export function calculatedCells(
	pivot: PivotTable,
	cache: PivotTable,
	fields: readonly string[],
	own: (record: CellValue[]) => string,
	limit: number,
): CalculatedCell[] | undefined {
	const axes = fields.map((field) => {
		const index = pivot.fields.indexOf(field);
		const items = shownItems(cache, field);
		// The records also hold the calculated items of this field that were solved before.
		for (const record of pivot.records) {
			const value = record[index] ?? null;
			const key = pivotValueKey(value);
			if (!items.has(key)) items.set(key, value);
		}
		return { index, items: [...items] };
	});
	if (axes.reduce((size, { items }) => size * items.length, 1) > limit) return undefined;
	const byKey = new Map<string, CalculatedCell>();
	let keys: { keys: string[]; values: CellValue[] }[] = [{ keys: [], values: [] }];
	for (const { items } of axes)
		keys = keys.flatMap((cell) =>
			items.map(([key, value]) => ({ keys: [...cell.keys, key], values: [...cell.values, value] })),
		);
	for (const { keys: path, values } of keys)
		byKey.set(JSON.stringify(path), { values, items: new Map() });
	for (const record of pivot.records) {
		const path = axes.map(({ index }) => pivotValueKey(record[index] ?? null));
		const { items } = byKey.get(JSON.stringify(path))!;
		const label = own(record);
		const list = items.get(label);
		if (list) list.push(record);
		else items.set(label, [record]);
	}
	return [...byKey.values()];
}
