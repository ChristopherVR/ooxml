// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createWorkbook, type PivotTable } from 'ooxml-core/xlsx';
import { createTestContext } from './commands/test-support';
import { pivotAnalyzeCommands } from './commands/pivot-context';
import { createPivotFieldsPaneSlot } from './pivot-fields-pane-slot';

afterEach(() => document.body.replaceChildren());

const setup = async () => {
	const ctx = createTestContext(createWorkbook());
	ctx.commands.registerAll(pivotAnalyzeCommands());
	const edit = ctx.session()!;
	[
		['Category', 'Region', 'Amount', 'Units'],
		['Fruit', 'East', 10, 1],
		['Fruit', 'West', 20, 2],
		['Veg', 'East', 5, 3],
	].forEach((line, r) => line.forEach((v, c) => edit.setCellInput(0, r, c, String(v))));
	edit.createPivotTable(
		0,
		{ row: 0, col: 6 },
		{ source: 'A1:D4', rowField: 'Category', valueField: 'Amount', layout: 'compact' },
	);
	const slot = createPivotFieldsPaneSlot(ctx);
	ctx.root.append(slot.element);
	const pivot = (): PivotTable => ctx.workbook()!.sheets[0]!.pivotTables![0]!;
	const settle = async () => {
		slot.refresh();
		for (let i = 0; i < 400 && slot.element.hidden && ctx.selection.get().active.col === 6; i++)
			await new Promise((resolve) => setTimeout(resolve, 20));
		slot.refresh();
	};
	return { ctx, edit, slot, pivot, settle };
};
const area = (el: HTMLElement, name: string) =>
	[...el.querySelectorAll<HTMLElement>(`[data-area="${name}"] [role="option"]`)].map(
		(node) => node.dataset.field,
	);
const checkbox = (el: HTMLElement, name: string) =>
	el.querySelector<HTMLInputElement>(`.xve-pivot-pane-field[data-field="${name}"] input`)!;
const change = (input: HTMLInputElement, checked: boolean) => {
	input.checked = checked;
	input.dispatchEvent(new Event('change', { bubbles: true }));
};
const key = (node: Element, init: KeyboardEventInit) =>
	node.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }));

describe('PivotTable Fields pane', () => {
	it('opens when the active cell enters a report and closes when it leaves', async () => {
		const { ctx, slot, settle } = await setup();
		ctx.select('A1');
		await settle();
		expect(slot.element.hidden).toBe(true);
		ctx.select('G1');
		await settle();
		expect(slot.element.hidden).toBe(false);
		expect(slot.element.getAttribute('aria-label')).toBe('PivotTable Fields');
		expect(area(slot.element, 'rows')).toEqual(['Category']);
		ctx.select('A1');
		await settle();
		expect(slot.element.hidden).toBe(true);
	});

	it('toggles with Field List and stays closed after the X until toggled again', async () => {
		const { ctx, slot, settle } = await setup();
		ctx.select('G1');
		await settle();
		slot.element.querySelector<HTMLButtonElement>('header button')!.click();
		expect(slot.element.hidden).toBe(true);
		await settle();
		expect(slot.element.hidden).toBe(true);
		expect(ctx.commands.get('pivot.field-list')?.checked?.(ctx)).toBe(false);
		await ctx.commands.run('pivot.field-list');
		expect(slot.element.hidden).toBe(false);
		expect(ctx.commands.get('pivot.field-list')?.checked?.(ctx)).toBe(true);
		await ctx.commands.run('pivot.field-list');
		expect(slot.element.hidden).toBe(true);
	});

	it('adds text fields to Rows and numeric fields to Values, one undo step each', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		change(checkbox(slot.element, 'Region'), true);
		expect(pivot().secondRowField).toBe('Region');
		expect(area(slot.element, 'rows')).toEqual(['Category', 'Region']);
		change(checkbox(slot.element, 'Units'), true);
		expect(pivot().additionalValues?.[0]?.field).toBe('Units');
		expect(area(slot.element, 'values')).toEqual(['Amount', 'Units']);
		edit.undo();
		expect(pivot().additionalValues).toBeUndefined();
		expect(pivot().secondRowField).toBe('Region');
		edit.undo();
		expect(pivot().secondRowField).toBeUndefined();
	});

	it('searches the checklist', async () => {
		const { ctx, slot, settle } = await setup();
		ctx.select('G1');
		await settle();
		const search = slot.element.querySelector<HTMLInputElement>('input[type="search"]')!;
		search.value = 'reg';
		search.dispatchEvent(new Event('input', { bubbles: true }));
		expect(
			[...slot.element.querySelectorAll('.xve-pivot-pane-field')].map(
				(node) => (node as HTMLElement).dataset.field,
			),
		).toEqual(['Region']);
	});

	it('moves with the keyboard and announces it', async () => {
		const { ctx, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		change(checkbox(slot.element, 'Region'), true);
		const second = slot.element.querySelector<HTMLElement>(
			'[data-area="rows"] [role="option"][data-field="Region"]',
		)!;
		key(second, { key: 'ArrowUp', altKey: true });
		expect(pivot().rowField).toBe('Region');
		expect(pivot().secondRowField).toBe('Category');
		expect(slot.element.querySelector('[role="status"]')?.textContent).toBe(
			'Region is in Rows, position 1 of 2.',
		);
		const moved = slot.element.querySelector<HTMLElement>(
			'[data-area="rows"] [role="option"][data-field="Region"]',
		)!;
		expect(
			slot.element.ownerDocument.activeElement === moved || ctx.root.activeElement === moved,
		).toBe(true);
		key(moved, { key: 'Delete' });
		expect(pivot().secondRowField).toBeUndefined();
		expect(pivot().rowField).toBe('Category');
	});

	it('moves between areas by drag and drop', async () => {
		const { ctx, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		change(checkbox(slot.element, 'Region'), true);
		const option = slot.element.querySelector<HTMLElement>(
			'[data-area="rows"] [role="option"][data-field="Region"]',
		)!;
		option.dispatchEvent(new Event('dragstart', { bubbles: true }));
		const columns = slot.element.querySelector<HTMLElement>('[data-area="columns"]')!;
		columns.dispatchEvent(new Event('dragover', { bubbles: true, cancelable: true }));
		columns.dispatchEvent(new Event('drop', { bubbles: true, cancelable: true }));
		expect(pivot().columnField).toBe('Region');
		expect(pivot().secondRowField).toBeUndefined();
	});

	it('reports a refused move instead of changing the report', async () => {
		const { ctx, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		const only = slot.element.querySelector<HTMLElement>('[data-area="rows"] [role="option"]')!;
		key(only, { key: 'Delete' });
		expect(pivot().rowField).toBe('Category');
		expect(slot.element.querySelector('[role="status"]')?.textContent).toBe(
			'A PivotTable needs at least one row field and one value field.',
		);
	});

	it('defers the layout until Update, as one undo step', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		const defer = slot.element.querySelector<HTMLInputElement>('.xve-pivot-pane-defer input')!;
		change(defer, true);
		change(checkbox(slot.element, 'Region'), true);
		change(checkbox(slot.element, 'Units'), true);
		expect(pivot().secondRowField).toBeUndefined();
		expect(area(slot.element, 'rows')).toEqual(['Category', 'Region']);
		const update = slot.element.querySelector<HTMLButtonElement>('.xve-pivot-pane-update')!;
		expect(update.disabled).toBe(false);
		update.click();
		expect(pivot().secondRowField).toBe('Region');
		expect(pivot().additionalValues?.[0]?.field).toBe('Units');
		expect(update.disabled).toBe(true);
		edit.undo();
		expect(pivot().secondRowField).toBeUndefined();
		expect(pivot().additionalValues).toBeUndefined();
	});

	it('is disabled with the reason in a read-only workbook', async () => {
		const { ctx, slot, pivot, settle } = await setup();
		ctx.setReadOnly(true);
		ctx.select('G1');
		await settle();
		expect(slot.element.hidden).toBe(false);
		expect(slot.element.querySelector<HTMLElement>('.xve-pivot-pane-note')?.hidden).toBe(false);
		expect(checkbox(slot.element, 'Region').disabled).toBe(true);
		change(checkbox(slot.element, 'Region'), true);
		expect(pivot().secondRowField).toBeUndefined();
	});

	it('says when the cells of the report are not what its layout gives', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		const note = slot.element.querySelector<HTMLElement>('.xve-pivot-pane-note')!;
		expect(note.hidden).toBe(true);
		const marks = Reflect.get(globalThis, Symbol.for('ooxml-core.xlsx.mixedPivots.v1')) as WeakMap<
			PivotTable,
			true
		>;
		marks.set(pivot(), true);
		slot.refresh();
		expect(note.hidden).toBe(false);
		expect(note.textContent).toContain('refresh it');
		expect(checkbox(slot.element, 'Region').disabled).toBe(false);
		edit.refreshPivotTable(0, pivot().name);
		slot.refresh();
		expect(note.hidden).toBe(true);
	});

	it('does not make an undo step for a move that changes nothing', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		change(checkbox(slot.element, 'Region'), true);
		const before = edit.undoLabel;
		const first = slot.element.querySelector<HTMLElement>(
			'[data-area="rows"] [role="option"][data-field="Category"]',
		)!;
		key(first, { key: 'ArrowUp', altKey: true });
		key(first, { key: 'Home', altKey: true });
		const last = slot.element.querySelector<HTMLElement>(
			'[data-area="rows"] [role="option"][data-field="Region"]',
		)!;
		key(last, { key: 'ArrowDown', altKey: true });
		expect(edit.undoLabel).toBe(before);
		expect(pivot().rowField).toBe('Category');
		expect(pivot().secondRowField).toBe('Region');
	});

	it('discards a deferred layout the report changed under, instead of reverting the change', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		change(slot.element.querySelector<HTMLInputElement>('.xve-pivot-pane-defer input')!, true);
		change(checkbox(slot.element, 'Region'), true);
		expect(pivot().secondRowField).toBeUndefined();
		// A dialog or a collaborator edits the report while the layout is deferred.
		edit.updatePivotTable(0, pivot().name, { aggregate: 'average' });
		slot.refresh();
		slot.element.querySelector<HTMLButtonElement>('.xve-pivot-pane-update')!.click();
		expect(pivot().aggregate).toBe('average');
		expect(pivot().secondRowField).toBeUndefined();
		expect(slot.element.querySelector('[role="status"]')?.textContent).toContain(
			'The report changed',
		);
	});

	it('keeps the caption of a value field and numbers a repeated one', async () => {
		const { ctx, edit, slot, pivot, settle } = await setup();
		ctx.select('G1');
		await settle();
		edit.updatePivotTable(0, pivot().name, { valueCaption: 'Total sales' });
		change(checkbox(slot.element, 'Units'), true);
		const first = slot.element.querySelector<HTMLElement>('[data-area="values"] [role="option"]')!;
		key(first, { key: 'ArrowDown', altKey: true });
		expect(pivot().additionalValues?.[0]?.caption).toBe('Total sales');
		expect(pivot().valueField).toBe('Units');
	});
});
