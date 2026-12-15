import { afterEach, expect, it, vi } from 'vitest';
import { getCell, loadXlsxChartEngine, parseRange, pivotChartButtons } from 'ooxml-core/xlsx';
import { installCommands } from '../commands';
import { GridView } from '../grid/grid-view';
import { paintPivotChartButtons } from '../grid/pivot-chart-buttons';
import { renderControl } from '../ribbon/controls';
import { chartDesignTab } from '../ribbon/tabs/contextual';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	setValue,
} from '../commands/test-support';

afterEach(() => document.body.replaceChildren());

const setup = () => {
	const ctx = createTestContext();
	const session = ctx.session()!;
	[
		['Category', 'Region', 'Amount'],
		['Fruit', 'East', 10],
		['Vegetables', 'West', 20],
		['Fruit', 'West', 30],
	].forEach((row, r) => row.forEach((value, c) => session.setCellInput(0, r, c, String(value))));
	ctx.select('A1:C4');
	return { ctx, session, stop: installCommands(ctx) };
};

it('changes the recommendation preview and inserts the chosen report as one undo step', async () => {
	const { ctx, session, stop } = setup();
	try {
		const done = ctx.commands.run('insert.recommended-pivot-tables');
		const dialog = await vi.waitFor(() => dialogEl(ctx, 'recommended-pivot-tables'));
		expect(dialog.querySelector('table')?.textContent).toContain('Fruit');
		setValue(inputByLabel<HTMLSelectElement>(dialog, 'PivotTable'), '1');
		expect(dialog.querySelector('table')?.textContent).toContain('West50');
		clickButton(dialog, 'Insert');
		expect(await done).toBe(true);
		expect(session.workbook.sheets[1]?.pivotTables?.[0]?.rowField).toBe('Region');
		expect(getCell(session.workbook.sheets[1]!, 4, 1)?.value).toBe(50);
		expect(session.undo()).toBe(true);
		expect(session.workbook.sheets).toHaveLength(1);
	} finally {
		stop();
	}
});

it('creates from a named table, edits the shared field filter and hides the chart buttons', async () => {
	const { ctx, session, stop } = setup();
	try {
		const table = session.createTable(0, parseRange('A1:C4')!, true);
		const done = ctx.commands.run('insert.pivot-chart');
		const dialog = await vi.waitFor(() => dialogEl(ctx, 'create-pivot-chart'));
		expect(inputByLabel(dialog, 'Source Range:').value).toBe(table.name);
		clickButton(dialog, 'OK');
		expect(await done).toBe(true);
		let chart = session.workbook.sheets[1]?.drawings[0];
		if (chart?.kind !== 'chart') throw new Error('Missing chart');
		expect(chart.series[0]?.values).toEqual([40, 20]);
		const filter = ctx.dialogs.open('pivot-chart-field', {
			chart,
			role: 'axis',
			field: 'Category',
		});
		const field = await vi.waitFor(() => dialogEl(ctx, 'pivot-field-filter'));
		const item = [...field.querySelectorAll('label')].find(
			(label) => label.textContent === 'Fruit',
		);
		item?.querySelector('input')?.click();
		clickButton(field, 'OK');
		expect(await filter).toBe(true);
		chart = session.workbook.sheets[1]?.drawings[0];
		if (chart?.kind !== 'chart') throw new Error('Missing chart');
		expect(chart.series[0]?.values).toEqual([20]);
		expect(await ctx.commands.run('chart.pivot-field-buttons')).toBe(true);
		chart = session.workbook.sheets[1]?.drawings[0];
		if (chart?.kind !== 'chart') throw new Error('Missing chart');
		expect(pivotChartButtons(chart).size).toBe(0);
	} finally {
		stop();
	}
});

it('checks each field role in Chart Design and paints just the enabled PivotChart buttons', async () => {
	await loadXlsxChartEngine();
	const { ctx, session, stop } = setup();
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	try {
		const name = session.createPivotTable(
			0,
			{ row: 6, col: 0 },
			{
				source: 'A1:C4',
				rowField: 'Category',
				columnField: 'Region',
				valueField: 'Amount',
			},
		);
		const index = session.addPivotChart(0, 0, name, {
			from: { row: 0, col: 6, rowOffset: 0, colOffset: 0 },
			ext: { cx: 4_000_000, cy: 2_000_000 },
		});
		ctx.selection.set({ drawing: index });
		const control = chartDesignTab()
			.groups.flatMap((group) => group.controls)
			.find((item) => item.kind === 'split' && item.command === 'chart.pivot-field-buttons');
		if (!control) throw new Error('Missing Field Buttons');
		const updates: Array<() => void> = [];
		const split = renderControl({ ctx, doc: document, updates, isHidden: () => false }, control)!;
		ctx.root.append(split);
		const caret = split.querySelector<HTMLButtonElement>('[data-split-caret]')!;
		const items = () => {
			for (const update of updates) update();
			caret.click();
			return [...ctx.root.querySelectorAll<HTMLButtonElement>('[role="menuitemcheckbox"]')];
		};
		const buttons = () => {
			const chart = session.workbook.sheets[0]!.drawings[index];
			if (chart?.kind !== 'chart') throw new Error('Missing chart');
			const node = document.createElement('div');
			paintPivotChartButtons(view, node, chart);
			return [...node.querySelectorAll('button')].map((button) => button.textContent);
		};
		const first = items();
		expect(first.map((item) => item.textContent)).toEqual([
			'Report filter',
			'Axis field',
			'Legend field',
			'Value field',
		]);
		first[2]!.click();
		expect(buttons()).toEqual(['Category', 'Sum of Amount']);
		const second = items();
		expect(second.map((item) => item.getAttribute('aria-checked'))).toEqual([
			'true',
			'true',
			'false',
			'true',
		]);
		second[3]!.click();
		expect(buttons()).toEqual(['Category']);
		await ctx.commands.run('chart.pivot-field-buttons');
		expect(buttons()).toEqual([]);
		await ctx.commands.run('chart.pivot-field-buttons-legend');
		expect(buttons()).toEqual(['Region']);
		session.updatePivotTable(0, name, {
			columnField: '',
			calculatedField: { name: 'DoubleAmount', field: 'Amount', factor: 2 },
		});
		await ctx.commands.run('chart.pivot-field-buttons-value');
		expect(buttons()).toEqual(['Sum of Amount', 'Sum of DoubleAmount']);
		ctx.setReadOnly(true);
		expect(ctx.commands.isEnabled('chart.pivot-field-buttons-axis')).toBe(false);
	} finally {
		view.destroy();
		stop();
	}
});

it('opens an axis filter for a combination chart only when the series are identifiable', async () => {
	await loadXlsxChartEngine();
	const { ctx, session, stop } = setup();
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	try {
		const name = session.createPivotTable(
			0,
			{ row: 6, col: 0 },
			{
				source: 'A1:C4',
				rowField: 'Category',
				columnField: 'Region',
				valueField: 'Amount',
			},
		);
		const index = session.addPivotChart(0, 0, name, {
			from: { row: 0, col: 6, rowOffset: 0, colOffset: 0 },
			ext: { cx: 4_000_000, cy: 2_000_000 },
		});
		const chart = session.workbook.sheets[0]!.drawings[index];
		if (chart?.kind !== 'chart') throw new Error('Missing PivotChart');
		const groups = chart.chartSpace!.plotArea.groups;
		const first = groups[0]!;
		const overlay = first.series.pop()!;
		groups.push({
			kind: 'line',
			element: 'lineChart',
			is3D: false,
			axisIds: first.axisIds,
			series: [overlay],
		});
		const paint = (field = 'Axis field: Category') => {
			const node = document.createElement('div');
			const current = session.workbook.sheets[0]!.drawings[index];
			if (current?.kind !== 'chart') throw new Error('Missing PivotChart');
			paintPivotChartButtons(view, node, current);
			return node.querySelector<HTMLButtonElement>(`[aria-label="${field}"]`)!;
		};
		const indexOfOverlay = overlay.index!;
		overlay.index = first.series[0]!.index!;
		expect(paint().getAttribute('aria-disabled')).toBe('true');
		overlay.index = indexOfOverlay;
		const axis = paint();
		expect(axis.hasAttribute('aria-disabled')).toBe(false);
		axis.click();
		const dialog = await vi.waitFor(() => dialogEl(ctx, 'pivot-field-filter'));
		const item = [...dialog.querySelectorAll('label')].find(
			(label) => label.textContent === 'Vegetables',
		);
		item!.querySelector('input')!.click();
		clickButton(dialog, 'OK');
		await vi.waitFor(() => {
			const edited = session.workbook.sheets[0]!.drawings[index];
			expect(edited).toMatchObject({
				series: [{ values: [10] }],
				extraGroups: [{ chartType: 'line', series: [{ values: [30] }] }],
			});
		});
		paint('Legend field: Region').click();
		const legend = await vi.waitFor(() => dialogEl(ctx, 'pivot-field-filter'));
		const west = [...legend.querySelectorAll('label')].find(
			(label) => label.textContent === 'West',
		);
		west!.querySelector('input')!.click();
		clickButton(legend, 'OK');
		await vi.waitFor(() => {
			const edited = session.workbook.sheets[0]!.drawings[index];
			expect(edited).not.toHaveProperty('extraGroups');
			expect(edited).toMatchObject({ series: [{ name: 'East', values: [10] }] });
		});
		session.undo();
		expect(session.workbook.sheets[0]!.drawings[index]).toHaveProperty('extraGroups');
	} finally {
		view.destroy();
		stop();
	}
});
