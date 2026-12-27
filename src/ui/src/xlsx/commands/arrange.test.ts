import { afterEach, expect, it } from 'vitest';
import { installCommands } from './index';
import { shapeSections } from './insert-shapes';
import { clickButton, createTestContext, dialogEl, inputByLabel } from './test-support';
import { createSelectionPane } from '../selection-pane';
import { setDrawingSelection } from '../drawing-selection';

afterEach(() => document.body.replaceChildren());

it('adds native drawings through the ribbon and groups selected shapes with undo', async () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const galleryItem = shapeSections(ctx)
			.flatMap((section) => section.items)
			.find((item) => item.id === 'rect');
		expect(galleryItem?.preview).toContain('<path');
		await ctx.commands.run('insert.shapes', galleryItem?.id);
		await ctx.commands.run('insert.shapes', 'ellipse');
		const open = ctx.commands.run('insert.text-box');
		const dialog = dialogEl(ctx, 'text-box');
		inputByLabel<HTMLTextAreaElement>(dialog, 'Text').value = 'Ribbon text';
		clickButton(dialog, 'OK');
		expect(await open).toBe(true);

		const sheet = ctx.workbook()?.sheets[0];
		expect(sheet?.drawings[2]).toMatchObject({
			shape: { textBox: true, text: { text: 'Ribbon text' } },
		});
		const pane = createSelectionPane(ctx);
		ctx.root.append(pane.element);
		await ctx.commands.run('arrange.selection-pane');
		expect(pane.element.hidden).toBe(false);
		const top = pane.element.querySelector<HTMLButtonElement>('li button');
		expect(top?.textContent).toBe('Text Box');
		top?.click();
		await ctx.commands.run('arrange.backward');
		expect(sheet?.drawings[1]).toMatchObject({ shape: { textBox: true } });
		setDrawingSelection(ctx, [0, 2]);
		expect(await ctx.commands.run('arrange.group')).toBe(true);
		expect(sheet?.drawings).toHaveLength(2);
		expect(ctx.session()?.undo()).toBe(true);
		expect(sheet?.drawings).toHaveLength(3);
	} finally {
		stop();
	}
});

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);

it('groups a shape, a picture and a chart, keeps a chart-holding group from turning, and regroups', async () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const session = ctx.session()!;
		const sheet = ctx.workbook()!.sheets[0]!;
		const box = {
			from: { row: 1, col: 1, rowOffset: 0, colOffset: 0 },
			ext: { cx: 900000, cy: 500000 },
		};
		session.addShape(0, box, { kind: 'preset', preset: 'rect', name: 'Box' });
		session.addImage(0, PNG, 'image/png', { ...box, from: { ...box.from, row: 6 } }, 'Logo');
		session.addChart(0, {
			anchor: { ...box, from: { ...box.from, row: 12 } },
			chartType: 'column',
			title: 'Sales',
			showLegend: true,
			series: [
				{
					valuesRef: 'Sheet1!$B$1:$B$2',
					categoriesRef: 'Sheet1!$A$1:$A$2',
					categories: [],
					values: [],
				},
			],
		});
		setDrawingSelection(ctx, [0, 1, 2]);
		expect(ctx.commands.isEnabled('arrange.group')).toBe(true);
		expect(ctx.commands.isEnabled('arrange.rotate-right')).toBe(false);
		expect(await ctx.commands.run('arrange.group')).toBe(true);
		expect(sheet.drawings).toHaveLength(1);
		setDrawingSelection(ctx, [0]);
		expect(ctx.commands.isEnabled('arrange.rotate-right')).toBe(false);
		expect(ctx.commands.isEnabled('arrange.flip-horizontal')).toBe(false);
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(true);
		expect(await ctx.commands.run('arrange.ungroup')).toBe(true);
		expect(sheet.drawings.map((d) => d.kind)).toEqual(['unsupported', 'image', 'chart']);
		expect(ctx.commands.isEnabled('arrange.regroup')).toBe(true);
		expect(await ctx.commands.run('arrange.regroup')).toBe(true);
		expect(sheet.drawings).toHaveLength(1);
		expect(ctx.commands.isEnabled('arrange.regroup')).toBe(false);

		// The Selection Pane lists the group's items, and Bring Forward moves one inside the group.
		const pane = createSelectionPane(ctx);
		ctx.root.append(pane.element);
		await ctx.commands.run('arrange.selection-pane');
		const items = [...pane.element.querySelectorAll<HTMLButtonElement>('button[data-group-path]')];
		expect(items.map((button) => button.dataset.groupPath)).toEqual(['2', '1', '0']);
		items[2]?.click();
		expect(ctx.commands.isEnabled('arrange.forward')).toBe(true);
		expect(ctx.commands.isEnabled('arrange.backward')).toBe(false);
		await ctx.commands.run('arrange.forward');
		const group = sheet.drawings[0];
		expect(group?.kind === 'unsupported' && group.shape?.children?.map((c) => c.kind)).toEqual([
			'picture',
			'shape',
			'graphicFrame',
		]);
		expect(ctx.session()?.undo()).toBe(true);
		const restored = sheet.drawings[0];
		expect(
			restored?.kind === 'unsupported' && restored.shape?.children?.map((c) => c.kind),
		).toEqual(['shape', 'picture', 'graphicFrame']);
	} finally {
		stop();
	}
});

it('does not group or ungroup charts in a shared workbook where not all see groups', () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const session = ctx.session()!;
		const box = {
			from: { row: 1, col: 1, rowOffset: 0, colOffset: 0 },
			ext: { cx: 900000, cy: 500000 },
		};
		session.addShape(0, box, { kind: 'preset', preset: 'rect', name: 'Box' });
		session.addChart(0, {
			anchor: { ...box, from: { ...box.from, row: 12 } },
			chartType: 'column',
			title: 'Sales',
			showLegend: true,
			series: [],
		});
		setDrawingSelection(ctx, [0, 1]);
		expect(ctx.commands.isEnabled('arrange.group')).toBe(true);
		ctx.collaborationActive = () => true;
		expect(ctx.commands.isEnabled('arrange.group')).toBe(false);
		ctx.collaborationActive = () => false;
		session.groupDrawings(0, [0, 1], 'G');
		setDrawingSelection(ctx, [0]);
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(true);
		ctx.collaborationActive = () => true;
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(false);
	} finally {
		stop();
	}
});

it('does not group or ungroup pictures in a shared workbook where not all see groups', () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const session = ctx.session()!;
		const at = (row: number) => ({
			from: { row, col: 1, rowOffset: 0, colOffset: 0 },
			ext: { cx: 900000, cy: 500000 },
		});
		session.addShape(0, at(1), { kind: 'preset', preset: 'rect', name: 'Box' });
		session.addImage(0, PNG, 'image/png', at(12), 'Logo');
		setDrawingSelection(ctx, [0, 1]);
		expect(ctx.commands.isEnabled('arrange.group')).toBe(true);
		ctx.collaborationActive = () => true;
		expect(ctx.commands.isEnabled('arrange.group')).toBe(false);
		ctx.collaborationActive = () => false;
		session.groupDrawings(0, [0, 1], 'G');
		setDrawingSelection(ctx, [0]);
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(true);
		ctx.collaborationActive = () => true;
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(false);
	} finally {
		stop();
	}
});

it('groups, ungroups and regroups pictures while everybody in the shared workbook sees groups', () => {
	const ctx = createTestContext();
	const stop = installCommands(ctx);
	try {
		const session = ctx.session()!;
		const at = (row: number) => ({
			from: { row, col: 1, rowOffset: 0, colOffset: 0 },
			ext: { cx: 900000, cy: 500000 },
		});
		session.addShape(0, at(1), { kind: 'preset', preset: 'rect', name: 'Box' });
		session.addImage(0, PNG, 'image/png', at(12), 'Logo');
		ctx.collaborationActive = () => true;
		const asked: (readonly number[])[] = [];
		let everybody = true;
		ctx.canGroupShared = (_sheet, drawings) => {
			asked.push(drawings);
			return everybody;
		};
		setDrawingSelection(ctx, [0, 1]);
		expect(ctx.commands.isEnabled('arrange.group')).toBe(true);
		expect(asked[0]).toEqual([0, 1]);
		session.groupDrawings(0, [0, 1], 'G');
		setDrawingSelection(ctx, [0]);
		expect(ctx.commands.isEnabled('arrange.ungroup')).toBe(true);
		session.ungroupDrawing(0, 0);
		setDrawingSelection(ctx, [0, 1]);
		expect(ctx.commands.isEnabled('arrange.regroup')).toBe(true);
		everybody = false;
		expect(ctx.commands.isEnabled('arrange.group')).toBe(false);
		expect(ctx.commands.isEnabled('arrange.regroup')).toBe(false);
	} finally {
		stop();
	}
});
