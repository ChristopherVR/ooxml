// Calculated items in the report. Excel evaluates an item's formula in each cell of the report at
// the finest level of the other row and column fields (`calculated-item-cells.ts`), with every item it names replaced by that
// item's sum there (zero when the item has no records in the cell), and adds those cells into
// subtotals and grand totals like any other item. Items its field hides still feed the formula,
// and while the field is on no axis the items add nothing. Measured in Excel 16 through
// `generate-excel-pivot-calculated.ps1` (`__fixtures__/excel-pivot-calc-item*.xlsx`).
import type { Value } from '../formula/values';
import { ERR } from '../formula/values';
import type { CellValue, PivotCalculatedItem, PivotTable, PivotValueField } from '../model';
import { pivotColumnFields, pivotRowFields } from './axes';
import { calculatedCells } from './calculated-item-cells';
import { compileCalculatedItem, type CalculatedItemFormula } from './calculated-item-formula';
import { pivotItemLabel, pivotValueKey } from './data';
import { evaluatePivotFormula } from './formula-fields';
import { applyPivotItemFilters, hiddenItemKeys } from './item-filters';
import { applyPivotGroups } from './groups';
import {
	pivotMeasureNumber,
	pivotMeasures,
	pivotSourceMeasures,
	setCalculatedValue,
} from './measures';

const MAX_ITEMS = 255;
const MAX_OVERRIDE_TERMS = 4096;
/** Records times fields, and formula tests, over every run: items can alternate between fields. */
const MAX_WORK = 4_000_000;
/** Cells an item is computed in, and values it adds to the records. */
const MAX_RECORDS = 1_000_000;
const TOO_LARGE = 'The calculated items of this PivotTable need too many calculations.';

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
	const names = new Map<string, string[]>();
	for (const { field, name } of items) {
		if (!names.has(field)) names.set(field, sourceItemNames(pivot, field));
		names.get(field)!.push(name);
	}
	return items.map((item) =>
		compileCalculatedItem(item.formula, item.field, names.get(item.field)!),
	);
}

export function calculatedItemFields(pivot: ItemHost): string[] {
	const grouped = new Set(pivot.fieldGroups?.map((group) => group.field));
	return pivot.fields.filter(
		(field) =>
			!pivot.dateFields?.includes(field) &&
			!grouped.has(field) &&
			pivot.pageFilter?.field !== field,
	);
}

export const supportsPivotCalculatedItems = (pivot: ItemHost): boolean =>
	calculatedItemFields(pivot).length > 0;

/**
 * Names and formula references are local to each field. With `strict` every reference must
 * exist, as when the items are entered.
 */
export function validatePivotCalculatedItems(pivot: ItemHost, strict = false): void {
	const list = pivot.calculatedItems;
	if (list === undefined) return;
	if (!Array.isArray(list) || !list.length || list.length > MAX_ITEMS)
		throw new Error('Enter a unique item name and a formula over the items of its field.');
	let terms = 0;
	for (const item of list) {
		for (const override of item?.overrides ?? []) {
			terms += 1 + override.when.length;
			if (terms > MAX_OVERRIDE_TERMS) throw new Error(TOO_LARGE);
		}
	}
	const eligible = new Set(calculatedItemFields(pivot));
	for (const field of new Set(list.map((item) => item?.field))) {
		if (!eligible.has(field))
			throw new Error('Choose an ungrouped source field for calculated items.');
		checkField(
			pivot,
			field,
			list.filter((item) => item.field === field),
			strict,
		);
	}
}

function checkField(
	pivot: ItemHost,
	field: string,
	list: PivotCalculatedItem[],
	strict: boolean,
): void {
	const source = new Set(sourceItemNames(pivot, field).map((name) => name.toLowerCase()));
	const names = list.map((item) => (typeof item?.name === 'string' ? item.name.toLowerCase() : ''));
	const compiled = compileCalculatedItems({ ...pivot, calculatedItems: list });
	const overrides = itemOverrides(pivot, list);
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
					[compiled[index]!, ...overrides[index]!.map((entry) => entry.formula)].some((formula) =>
						[...formula.refs.values()].some((ref) => {
							const key = ref.toLowerCase();
							return !source.has(key) && !names.includes(key);
						}),
					)),
		)
	)
		throw new Error('Enter a unique item name and a formula over the items of its field.');
	const state = new Map<number, 'visiting' | 'done'>();
	const visit = (index: number): void => {
		if (state.get(index) === 'done') return;
		if (state.get(index) === 'visiting')
			throw new Error('A calculated item cannot refer to itself.');
		state.set(index, 'visiting');
		for (const formula of [compiled[index]!, ...overrides[index]!.map((entry) => entry.formula)])
			for (const ref of formula.refs.values()) {
				const next = names.indexOf(ref.toLowerCase());
				if (next >= 0) visit(next);
			}
		state.set(index, 'done');
	};
	list.forEach((_item, index) => visit(index));
}

/** Resolve typed cache values once, before walking report intersections. */
function itemOverrides(
	pivot: Pick<PivotTable, 'fields' | 'records'>,
	items: PivotCalculatedItem[],
) {
	const byField = new Map<number, Set<string>>();
	const field = items[0]!.field;
	const names = items.some((item) => item.overrides?.length)
		? [...sourceItemNames(pivot, field), ...items.map((item) => item.name)]
		: [];
	const invalid = () =>
		new Error('Enter a unique item name and a formula over the items of its field.');
	return items.map((item) => {
		const areas = new Set<string>();
		return (item.overrides ?? []).map(({ when, formula }) => {
			const compiled = compileCalculatedItem(formula, field, names);
			if (!compiled || !when.length || when.length >= pivot.fields.length) throw invalid();
			const tests = when
				.map((rule) => {
					const index = pivot.fields.indexOf(rule.field);
					if (index < 0 || rule.field === field) throw invalid();
					if (!byField.has(index))
						byField.set(
							index,
							new Set(pivot.records.map((row) => pivotValueKey(row[index] ?? null))),
						);
					const key = pivotValueKey(rule.item);
					if (!byField.get(index)!.has(key))
						throw new Error('The source no longer contains a calculated item field.');
					return { index, key };
				})
				.sort((a, b) => a.index - b.index);
			const id = JSON.stringify(tests);
			if (areas.has(id) || new Set(tests.map((test) => test.index)).size !== tests.length)
				throw invalid();
			areas.add(id);
			return { tests, formula: compiled };
		});
	});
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
		...item,
		field: item.field,
		name: typeof item.name === 'string' ? item.name.trim() : item.name,
		formula: compiled[index]?.canonical ?? item.formula,
	}));
}

/** Restrict source rows first. In solve order, synthesize calculated items at the
 * intersections of the other axes, including the calculated items solved before.
 * Keep hidden inputs until their formulas have been evaluated. */
export function applyCalculatedItems(pivot: PivotTable, cache: PivotTable = pivot): PivotTable {
	const axes = new Set([...pivotRowFields(pivot), ...pivotColumnFields(pivot)]);
	const fields = new Set(
		(pivot.calculatedItems ?? []).map((item) => item.field).filter((f) => axes.has(f)),
	);
	if (!fields.size) return applyPivotGroups(applyPivotItemFilters(pivot));
	const filtered = applyPivotItemFilters({
		...pivot,
		itemFilters: (pivot.itemFilters ?? []).filter((entry) => !fields.has(entry.field)),
	});
	let projected = applyPivotGroups({ ...pivot, records: filtered.records });
	const solvers = new Map([...fields].map((field) => [field, fieldSolver(pivot, cache, field)]));
	const budget = { left: MAX_WORK };
	for (const { field, from, to } of solveRuns(pivot.calculatedItems!, fields))
		projected = addItems(projected, cache, solvers.get(field)!, from, to, budget);
	// Hidden items feed the formulas of every field, so they leave the report last.
	const hidden = [...fields]
		.map((field) => ({ at: pivot.fields.indexOf(field), keys: hiddenItemKeys(pivot, field) }))
		.filter(({ keys }) => keys.size);
	if (!hidden.length) return projected;
	return {
		...projected,
		records: projected.records.filter((row) =>
			hidden.every(({ at, keys }) => !keys.has(pivotValueKey(row[at] ?? null))),
		),
	};
}

/**
 * The calculated items in Excel's solve order (their order in the cache), as runs of one field.
 * `from` and `to` bound the run within the items of its field. Where calculated items of two
 * fields cross, the later formula decides the cell, so each run reads the results of the runs
 * before it.
 */
function solveRuns(
	items: readonly PivotCalculatedItem[],
	fields: ReadonlySet<string>,
): { field: string; from: number; to: number }[] {
	const counts = new Map<string, number>();
	const runs: { field: string; from: number; to: number }[] = [];
	for (const { field } of items) {
		if (!fields.has(field)) continue;
		const from = counts.get(field) ?? 0;
		counts.set(field, from + 1);
		const last = runs.at(-1);
		if (last?.field === field) last.to = from + 1;
		else runs.push({ field, from, to: from + 1 });
	}
	return runs;
}

export const hasGroupedFields = (pivot: Pick<PivotTable, 'fieldGroups' | 'dateGroups'>): boolean =>
	!!(pivot.fieldGroups?.length || pivot.dateGroups?.length);

/**
 * Microsoft documents that the summary function of a field cannot change while the report has
 * calculated items ("Change the summary function or custom calculation for a field in a
 * PivotTable"). Functions a loaded report already uses stay: its cells matched Excel's.
 */
export function assertCalculatedItemReport(next: PivotTable, old: PivotTable): void {
	if (!next.calculatedItems?.length) return;
	// Excel 16 cannot open a workbook with both, whichever field is grouped (measured). A report an
	// earlier version saved that way can still be edited, so that either can be taken out.
	if (hasGroupedFields(next) && !(old.calculatedItems?.length && hasGroupedFields(old)))
		throw new Error('A PivotTable cannot have both calculated items and grouped fields.');
	const known = new Set(
		old.calculatedItems?.length
			? pivotMeasures(old).map(({ field, aggregate }) => `${aggregate}\u0000${field}`)
			: [],
	);
	if (
		pivotMeasures(next).some(
			({ field, aggregate }) => aggregate !== 'sum' && !known.has(`${aggregate}\u0000${field}`),
		)
	)
		throw new Error('A PivotTable with calculated items can only add value fields that use Sum.');
}

/** What every run of a field's items reads: it depends on the cache only, so it is made once. */
function fieldSolver(pivot: PivotTable, cache: PivotTable, field: string) {
	const items = pivot.calculatedItems!.filter((item) => item.field === field);
	const at = pivot.fields.indexOf(field);
	const overrides = itemOverrides(cache, items);
	return {
		field,
		items,
		at,
		source: new Set(cache.records.map((record) => labelKey(record[at] ?? null))),
		names: items.map((item) => item.name.toLowerCase()),
		compiled: compileCalculatedItems({ ...cache, calculatedItems: items }),
		overrides,
		terms: overrides.reduce(
			(sum, entries) => sum + entries.reduce((count, entry) => count + entry.tests.length, 0),
			0,
		),
	};
}

/**
 * What an item is computed for: the value fields, with a calculated field replaced by the source
 * fields it reads. Excel evaluates calculated fields last, over sums that count the calculated
 * items (measured, `excel-pivot-items-field-crossed.xlsx`).
 */
function calculatedMeasures(pivot: PivotTable): PivotValueField[] {
	const out = new Map<string, PivotValueField>();
	for (const measure of pivotMeasures(pivot))
		for (const one of pivotSourceMeasures(pivot, measure))
			out.set(`${one.aggregate}\u0000${one.field}`, one);
	return [...out.values()];
}

function addItems(
	pivot: PivotTable,
	cache: PivotTable,
	solver: ReturnType<typeof fieldSolver>,
	from: number,
	to: number,
	budget: { left: number },
): PivotTable {
	const { field, items, at, source, names, compiled, overrides, terms } = solver;
	budget.left -= pivot.records.length * pivot.fields.length;
	if (budget.left < 0) throw new Error(TOO_LARGE);
	const selected = pivot.pageFilter;
	const axes = [...pivotRowFields(pivot), ...pivotColumnFields(pivot)].filter(
		(name) => name !== field,
	);
	const cells = calculatedCells(
		pivot,
		cache,
		axes,
		(record) => labelKey(record[at] ?? null),
		MAX_RECORDS,
	);
	if (!cells) throw new Error(TOO_LARGE);
	// The added records belong to the item the report filter shows.
	const page = selected && selected.item !== undefined ? [selected.field] : [];
	const others = [...axes, ...page].map((name) => pivot.fields.indexOf(name));
	if (page.length) for (const { values } of cells) values.push(selected!.item!);
	const base = pivot.records;
	const positions = new Map(axes.map((name, position) => [pivot.fields.indexOf(name), position]));
	const measures = calculatedMeasures(pivot);
	const size = cells.length * (to - from);
	budget.left -= size * pivot.fields.length + cells.length * (items.length + terms);
	if (
		budget.left < 0 ||
		cells.length * terms > 2_000_000 ||
		size * (pivot.fields.length + measures.length) > MAX_RECORDS ||
		(base.length + size) * pivot.fields.length > 2_000_000
	)
		throw new Error(TOO_LARGE);
	const extra: CellValue[][] = [];
	for (const cell of cells) {
		const formulas = compiled.map((fallback, index) => {
			// Of the formulas for single cells the last one that matches decides, however narrow the
			// others are, and one for an item of the report filter is never used (measured).
			let result = fallback;
			for (const entry of overrides[index]!) {
				if (
					!entry.tests.every((test) => {
						const position = positions.get(test.index);
						return (
							position !== undefined && pivotValueKey(cell.values[position] ?? null) === test.key
						);
					})
				)
					continue;
				result = entry.formula;
			}
			return result;
		});
		const records = items.slice(from, to).map((item) => {
			const record = Array<CellValue>(pivot.fields.length).fill(null);
			others.forEach((index, k) => (record[index] = cell.values[k]!));
			record[at] = item.name;
			return record;
		});
		for (const measure of measures) {
			const memo = new Map<number, CellValue>();
			const value = (index: number, depth: number): CellValue => {
				const known = memo.get(index);
				if (known !== undefined) return known;
				const formula = formulas[index];
				if (!formula || depth > 64) return ERR.REF as CellValue;
				const scope = new Map<string, Value>();
				for (const [name, ref] of formula.refs) {
					const key = ref.toLowerCase();
					const other = names.indexOf(key);
					// An earlier run already holds its items' results at this intersection.
					const total =
						other >= from
							? value(other, depth + 1)
							: other >= 0 || source.has(key)
								? (pivotMeasureNumber(pivot, cell.items.get(key) ?? [], measure) ?? 0)
								: (ERR.REF as CellValue);
					scope.set(name, total as Value);
				}
				const result = evaluatePivotFormula(formula.ast, scope);
				memo.set(index, result);
				return result;
			};
			records.forEach((record, index) =>
				setCalculatedValue(record, measure, value(from + index, 0)),
			);
		}
		extra.push(...records);
	}
	return { ...pivot, records: [...base, ...extra] };
}
