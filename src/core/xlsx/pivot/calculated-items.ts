// Calculated items in the report. Excel evaluates an item's formula in each cell of the report at
// the finest level of the other row and column fields, with every item it names replaced by that
// item's sum there (zero when the item has no records in the cell), and adds those cells into
// subtotals and grand totals like any other item. Items its field hides still feed the formula,
// and while the field is on no axis the items add nothing. Measured in Excel 16 through
// `generate-excel-pivot-calculated.ps1` (`__fixtures__/excel-pivot-calc-item*.xlsx`).
import type { Value } from '../formula/values';
import { ERR } from '../formula/values';
import type { CellValue, PivotCalculatedItem, PivotTable } from '../model';
import { pivotColumnFields, pivotRowFields } from './axes';
import { compileCalculatedItem, type CalculatedItemFormula } from './calculated-item-formula';
import { pivotItemLabel, pivotValueKey } from './data';
import { evaluatePivotFormula } from './formula-fields';
import { applyPivotItemFilters, hiddenItemKeys } from './item-filters';
import { aggregateValues, pivotMeasures } from './measures';

const MAX_ITEMS = 255;

/** What the checks read of a report. */
type ItemHost = Pick<
	PivotTable,
	| 'fields'
	| 'records'
	| 'calculatedItems'
	| 'formulaFields'
	| 'calculatedField'
	| 'fieldGroups'
	| 'dateGroups'
	| 'dateFields'
	| 'pageFilter'
	| 'condition'
	| 'moreConditions'
	| 'valueField'
	| 'aggregate'
	| 'valueCaption'
	| 'valueNumberFormat'
	| 'additionalValues'
>;

/** How an item is matched by name: its label, case-insensitively. */
const labelKey = (value: CellValue) => String(pivotItemLabel(value)).toLowerCase();

/** The names of the source items of `field` a formula may read. */
function sourceItemNames(pivot: Pick<PivotTable, 'fields' | 'records'>, field: string): string[] {
	const at = pivot.fields.indexOf(field);
	const names = new Map<string, string>();
	for (const record of pivot.records) {
		const label = String(pivotItemLabel(record[at] ?? null));
		if (!names.has(label.toLowerCase())) names.set(label.toLowerCase(), label);
	}
	return [...names.values()];
}

/** Compiles every calculated item against the source items and the other calculated items. */
export function compileCalculatedItems(
	pivot: Pick<PivotTable, 'fields' | 'records' | 'calculatedItems'>,
): (CalculatedItemFormula | null)[] {
	const items = pivot.calculatedItems ?? [];
	const field = items[0]?.field;
	if (field === undefined) return [];
	const names = [...sourceItemNames(pivot, field), ...items.map((item) => item.name)];
	return items.map((item) => compileCalculatedItem(item.formula, field, names));
}

/** Whether the report can take calculated items (the Calculated Item command). */
export const supportsPivotCalculatedItems = (pivot: ItemHost): boolean =>
	!(
		pivot.formulaFields?.length ||
		pivot.calculatedField ||
		pivot.fieldGroups?.length ||
		pivot.dateGroups?.length ||
		pivot.pageFilter ||
		pivot.condition ||
		pivot.moreConditions?.length ||
		pivotMeasures(pivot).some((measure) => measure.aggregate !== 'sum')
	);

/**
 * Checks the calculated items: one field, unique names that are not source items, formulas over
 * that field's items, no item reaching itself, and a report Excel computes the same way (sums
 * only, no groups, calculated fields, report filters or label and value filters). With `strict`
 * every item a formula names must exist, as when the items are entered.
 */
export function validatePivotCalculatedItems(pivot: ItemHost, strict = false): void {
	const list = pivot.calculatedItems;
	if (list === undefined) return;
	if (!supportsPivotCalculatedItems(pivot))
		throw new Error(
			'Calculated items need sum value fields and a PivotTable without groups, calculated fields, report filters or label and value filters.',
		);
	const field = list[0]?.field;
	if (
		!Array.isArray(list) ||
		!list.length ||
		list.length > MAX_ITEMS ||
		field === undefined ||
		!pivot.fields.includes(field) ||
		pivot.dateFields?.includes(field)
	)
		throw new Error('Enter a unique item name and a formula over the items of its field.');
	const source = new Set(sourceItemNames(pivot, field).map((name) => name.toLowerCase()));
	const names = list.map((item) => (typeof item?.name === 'string' ? item.name.toLowerCase() : ''));
	const compiled = compileCalculatedItems(pivot);
	if (
		new Set(names).size !== names.length ||
		list.some(
			(item, index) =>
				!item ||
				item.field !== field ||
				!item.name.trim() ||
				item.name.length > 255 ||
				source.has(names[index]!) ||
				typeof item.formula !== 'string' ||
				!compiled[index] ||
				(strict &&
					[...compiled[index].refs.values()].some((ref) => {
						const key = ref.toLowerCase();
						return !source.has(key) && !names.includes(key);
					})),
		)
	)
		throw new Error('Enter a unique item name and a formula over the items of its field.');
	const state = new Map<number, 'visiting' | 'done'>();
	const visit = (index: number): void => {
		if (state.get(index) === 'done') return;
		if (state.get(index) === 'visiting')
			throw new Error('A calculated item cannot refer to itself.');
		state.set(index, 'visiting');
		for (const ref of compiled[index]!.refs.values()) {
			const next = names.indexOf(ref.toLowerCase());
			if (next >= 0) visit(next);
		}
		state.set(index, 'done');
	};
	list.forEach((_item, index) => visit(index));
}

/**
 * The items with their formulas written as Excel stores them (`Region[East]` for a typed `East`);
 * a formula that does not compile is kept for the checks to refuse.
 */
export function canonicalCalculatedItems(
	pivot: Pick<PivotTable, 'fields' | 'records' | 'calculatedItems'>,
): PivotCalculatedItem[] {
	const compiled = compileCalculatedItems(pivot);
	return (pivot.calculatedItems ?? []).map((item, index) => ({
		field: item.field,
		name: typeof item.name === 'string' ? item.name.trim() : item.name,
		formula: compiled[index]?.canonical ?? item.formula,
	}));
}

/** The calculated items' field when it sits on the rows or columns. */
function activeField(pivot: PivotTable): string | undefined {
	const field = pivot.calculatedItems?.[0]?.field;
	return field !== undefined &&
		[...pivotRowFields(pivot), ...pivotColumnFields(pivot)].includes(field)
		? field
		: undefined;
}

/**
 * The report's records with its item filters applied, plus one record per calculated item for
 * each combination of the other row and column fields, holding the item's value in every summed
 * field. The cache keeps only the source records; this projection only feeds the report.
 */
export function applyCalculatedItems(pivot: PivotTable): PivotTable {
	const field = activeField(pivot);
	if (!field) return applyPivotItemFilters(pivot);
	const items: PivotCalculatedItem[] = pivot.calculatedItems!;
	const at = pivot.fields.indexOf(field);
	const others = [...pivotRowFields(pivot), ...pivotColumnFields(pivot)]
		.filter((name) => name !== field)
		.map((name) => pivot.fields.indexOf(name));
	// Hidden items of the field still feed its calculated items.
	const base = applyPivotItemFilters({
		...pivot,
		itemFilters: (pivot.itemFilters ?? []).filter((entry) => entry.field !== field),
	}).records;
	const combos = new Map<string, { values: CellValue[]; items: Map<string, CellValue[][]> }>();
	for (const record of base) {
		const key = others.map((index) => pivotValueKey(record[index] ?? null)).join('\u0000');
		let combo = combos.get(key);
		if (!combo) {
			combo = { values: others.map((index) => record[index] ?? null), items: new Map() };
			combos.set(key, combo);
		}
		const label = labelKey(record[at] ?? null);
		const list = combo.items.get(label);
		if (list) list.push(record);
		else combo.items.set(label, [record]);
	}
	const source = new Set(pivot.records.map((record) => labelKey(record[at] ?? null)));
	const names = items.map((item) => item.name.toLowerCase());
	const compiled = compileCalculatedItems(pivot);
	const summed = [...new Set(pivotMeasures(pivot).map((m) => pivot.fields.indexOf(m.field)))];
	const hidden = hiddenItemKeys(pivot, field);
	const extra: CellValue[][] = [];
	for (const combo of combos.values()) {
		const records = items.map((item) => {
			const record = Array<CellValue>(pivot.fields.length).fill(null);
			others.forEach((index, k) => (record[index] = combo.values[k]!));
			record[at] = item.name;
			return record;
		});
		for (const measure of summed) {
			const memo = new Map<number, CellValue>();
			const value = (index: number, depth: number): CellValue => {
				const known = memo.get(index);
				if (known !== undefined) return known;
				const formula = compiled[index];
				if (!formula || depth > 64) return ERR.REF as CellValue;
				const scope = new Map<string, Value>();
				for (const [name, ref] of formula.refs) {
					const key = ref.toLowerCase();
					const other = names.indexOf(key);
					const total =
						other >= 0
							? value(other, depth + 1)
							: source.has(key)
								? (aggregateValues(combo.items.get(key) ?? [], measure, 'sum') ?? 0)
								: (ERR.REF as CellValue);
					scope.set(name, total as Value);
				}
				const result = evaluatePivotFormula(formula.ast, scope);
				memo.set(index, result);
				return result;
			};
			records.forEach((record, index) => (record[measure] = value(index, 0)));
		}
		for (const record of records)
			if (!hidden.has(pivotValueKey(record[at] ?? null))) extra.push(record);
	}
	return { ...pivot, records: [...applyPivotItemFilters(pivot).records, ...extra] };
}
