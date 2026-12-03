import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import type { PivotTable } from '../model';
import { createWorkbook } from '../workbook';
import {
	checkPivotField,
	movePivotField,
	pivotAreaItems,
	pivotChecklistFields,
	pivotFieldChecked,
	pivotFieldIsNumeric,
	pivotFieldLayout,
	pivotLayoutPatch,
	pivotLayoutsEqual,
	removePivotField,
	removePivotItem,
	type PivotFieldLayout,
	type PivotFieldResult,
} from './field-areas';

const setup = () => {
	const wb = createWorkbook({ sheets: ['Data', 'Report'] });
	const edit = createEditSession(wb);
	const rows = [
		['Category', 'Region', 'Amount', 'Units'],
		['Fruit', 'East', 10, 1],
		['Fruit', 'West', 20, 2],
		['Veg', 'East', 5, 3],
		['Veg', 'West', 15, 4],
	];
	rows.forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, String(value))));
	edit.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{ source: 'Data!A1:D5', rowField: 'Category', valueField: 'Amount' },
	);
	const pivot = () => wb.sheets[1]!.pivotTables![0] as PivotTable;
	const layout = () => pivotFieldLayout(pivot());
	const ok = (result: PivotFieldResult): PivotFieldLayout => {
		if ('error' in result) throw new Error(result.error);
		return result.layout;
	};
	const apply = (next: PivotFieldLayout) =>
		edit.updatePivotTable(1, pivot().name, pivotLayoutPatch(pivot(), next));
	return { wb, edit, pivot, layout, ok, apply, context: () => ({ pivot: pivot() }) };
};

describe('PivotTable field areas', () => {
	it('lists the areas of a report', () => {
		const { layout, pivot } = setup();
		const items = pivotAreaItems(layout());
		expect(items.rows.map((i) => i.field)).toEqual(['Category']);
		expect(items.values.map((i) => i.caption)).toEqual([pivot().valueCaption]);
		expect(items.columns).toEqual([]);
		expect(items.filters).toEqual([]);
		expect(pivotChecklistFields(pivot())).toEqual(['Category', 'Region', 'Amount', 'Units']);
	});

	it('decides where a checked field goes: numbers to Values, text to Rows', () => {
		const { pivot, layout, ok, apply, context } = setup();
		expect(pivotFieldIsNumeric(pivot(), 'Units')).toBe(true);
		expect(pivotFieldIsNumeric(pivot(), 'Region')).toBe(false);
		expect(pivotFieldIsNumeric(pivot(), 'Units', new Set(['Units']))).toBe(false);
		const withRegion = ok(checkPivotField(context(), layout(), 'Region'));
		expect(withRegion.rows).toEqual(['Category', 'Region']);
		apply(withRegion);
		const withUnits = ok(checkPivotField(context(), layout(), 'Units'));
		expect(withUnits.measures.map((m) => m.field)).toEqual(['Amount', 'Units']);
		expect(withUnits.measures[1]!.aggregate).toBe('sum');
		apply(withUnits);
		expect(pivot().additionalValues?.[0]?.field).toBe('Units');
		expect(pivotFieldChecked(layout(), 'Units')).toBe(true);
	});

	it('moves fields between areas and reorders them, one undo step per edit', () => {
		const { pivot, layout, ok, apply, context, edit } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Region')));
		const steps = edit.undoLabel;
		const moved = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).rows[1]!, 'columns'),
		);
		expect(moved.rows).toEqual(['Category']);
		expect(moved.columns).toEqual(['Region']);
		apply(moved);
		expect(pivot().columnField).toBe('Region');
		edit.undo();
		expect(pivot().columnField).toBeUndefined();
		expect(pivot().secondRowField).toBe('Region');
		expect(typeof steps).toBe('function');
		const first = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).rows[1]!, 'rows', 0),
		);
		apply(first);
		expect(pivot().rowField).toBe('Region');
		expect(pivot().secondRowField).toBe('Category');
	});

	it('moves a field to the report filter and rejects a second filter field', () => {
		const { pivot, layout, ok, apply, context } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Region')));
		const filtered = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).rows[1]!, 'filters'),
		);
		apply(filtered);
		expect(pivot().pageFilter?.field).toBe('Region');
		const result = movePivotField(
			context(),
			layout(),
			{ area: 'rows', index: -1, kind: 'field', field: 'Category' },
			'filters',
		);
		expect(result).toEqual({ error: 'Only one report filter field is supported.' });
	});

	it('shows Values in Columns for several measures and moves it to Rows', () => {
		const { pivot, layout, ok, apply, context } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Units')));
		let items = pivotAreaItems(layout());
		expect(items.columns.map((i) => i.kind)).toEqual(['axis-values']);
		const values = items.columns[0]!;
		const toRows = ok(movePivotField(context(), layout(), values, 'rows', 0));
		apply(toRows);
		expect(pivot().valuesAxis).toBe('rows');
		expect(pivot().valuesPosition).toBe(0);
		items = pivotAreaItems(layout());
		expect(items.rows.map((i) => i.kind)).toEqual(['axis-values', 'field']);
		expect(movePivotField(context(), layout(), values, 'filters')).toEqual({
			error: 'Values can only be in Rows or Columns.',
		});
	});

	it('reorders and removes value fields, promoting the next one', () => {
		const { pivot, layout, ok, apply, context } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Units')));
		const swap = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).values[1]!, 'values', 0),
		);
		apply(swap);
		expect(pivot().valueField).toBe('Units');
		expect(pivot().additionalValues?.[0]?.field).toBe('Amount');
		const removed = ok(removePivotItem(layout(), pivotAreaItems(layout()).values[0]!));
		apply(removed);
		expect(pivot().valueField).toBe('Amount');
		expect(pivot().additionalValues).toBeUndefined();
		expect(pivot().valuesAxis ?? 'columns').toBe('columns');
	});

	it('keeps at least one row field and one value field', () => {
		const { layout } = setup();
		expect(removePivotField(layout(), 'Category')).toHaveProperty('error');
		expect(removePivotField(layout(), 'Amount')).toHaveProperty('error');
	});

	it('unchecks a field everywhere', () => {
		const { layout, ok, apply, context, pivot } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Region')));
		apply(ok(checkPivotField(context(), layout(), 'Units')));
		const removed = ok(removePivotField(layout(), 'Region'));
		expect(removed.rows).toEqual(['Category']);
		apply(removed);
		expect(pivot().secondRowField).toBeUndefined();
		expect(pivotFieldChecked(layout(), 'Region')).toBe(false);
	});

	it('keeps the page item when the filter field stays', () => {
		const { layout, ok, apply, context, pivot, edit } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Region')));
		apply(ok(movePivotField(context(), layout(), pivotAreaItems(layout()).rows[1]!, 'filters')));
		edit.updatePivotTable(1, pivot().name, { pageFilter: { field: 'Region', item: 'East' } });
		apply(ok(checkPivotField(context(), layout(), 'Units')));
		expect(pivot().pageFilter).toEqual({ field: 'Region', item: 'East' });
	});

	it('moves a field that is already on an axis instead of refusing it', () => {
		const { layout, ok, apply, context, pivot } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Region')));
		const moved = ok(
			movePivotField(
				context(),
				layout(),
				{ area: 'rows', index: -1, kind: 'field', field: 'Region' },
				'columns',
			),
		);
		expect(moved.rows).toEqual(['Category']);
		expect(moved.columns).toEqual(['Region']);
		apply(moved);
		expect(pivot().columnField).toBe('Region');
	});

	it('adds a field to Values twice with a numbered caption', () => {
		const { layout, ok, apply, context, pivot } = setup();
		const twice = ok(
			movePivotField(
				context(),
				layout(),
				{ area: 'rows', index: -1, kind: 'field', field: 'Amount' },
				'values',
			),
		);
		expect(twice.measures.map((m) => m.caption)).toEqual(['Sum of Amount', 'Sum of Amount2']);
		apply(twice);
		expect(pivot().additionalValues?.[0]?.caption).toBe('Sum of Amount2');
	});

	it('keeps the caption of the first value field when it is reordered', () => {
		const { layout, ok, apply, context, pivot, edit } = setup();
		apply(ok(checkPivotField(context(), layout(), 'Units')));
		edit.updatePivotTable(1, pivot().name, { valueCaption: 'Total sales' });
		expect(pivot().valueCaption).toBe('Total sales');
		const swap = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).values[0]!, 'values', 1),
		);
		apply(swap);
		expect(pivot().additionalValues?.[0]).toMatchObject({
			field: 'Amount',
			caption: 'Total sales',
		});
		apply(
			ok(movePivotField(context(), layout(), pivotAreaItems(layout()).values[1]!, 'values', 0)),
		);
		expect(pivot().valueCaption).toBe('Total sales');
	});

	it('compares layouts so a move that changes nothing can be skipped', () => {
		const { layout, ok, context } = setup();
		const same = ok(
			movePivotField(context(), layout(), pivotAreaItems(layout()).rows[0]!, 'rows', 0),
		);
		expect(pivotLayoutsEqual(same, layout())).toBe(true);
	});
});
