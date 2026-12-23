import type { PptxSlide, TablePptxElement } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it, vi } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import type { RibbonGalleryContext } from './gallery-types';
import { createTableBorderPen } from './table-border-pen';

const table = (rtl = false, id = 't1'): TablePptxElement => ({
	id,
	type: 'table',
	x: 0,
	y: 0,
	width: 200,
	height: 80,
	tableData: {
		columnWidths: [0.5, 0.5],
		rtl,
		rows: [0, 1].map((r) => ({ height: 40, cells: [{ text: `${r}0` }, { text: `${r}1` }] })),
	},
});
const context = (element = table()): RibbonGalleryContext => ({
	element,
	tablePen: createTableBorderPen(),
});
const action = (stroke: number[], elementId = 't1', rows = [0, 0.5, 1]) =>
	JSON.stringify({ elementId, stroke, rows, snap: [0.02, 0.02] });
const cells = (result: ReturnType<typeof applyRibbonGalleryItem>) => {
	if (result?.kind !== 'element') throw new Error('expected an element result');
	const { tableData } = result.patch as TablePptxElement;
	return { id: result.elementId, columns: tableData!.columnWidths, rows: tableData!.rows };
};

beforeAll(async () => void (await loadOnDemand()), 120_000);

describe('Table Design > Draw Table and Eraser', () => {
	it('toggles the one tool that is on, and hands the element what to run', () => {
		const ctx = context();
		const changed = vi.fn<() => void>();
		ctx.tablePen!.subscribe(changed);
		expect(buildRibbonGallery('tableDrawTable', ctx).command).toMatchObject({ pressed: false });
		expect(applyRibbonGalleryItem('tableDrawTable', 'run', ctx)).toBeNull();
		const on = buildRibbonGallery('tableDrawTable', ctx).command;
		expect(on).toMatchObject({ pressed: true, canvasTool: { tool: 'draw', color: '#000000' } });
		applyRibbonGalleryItem('tableEraser', 'run', ctx);
		expect(buildRibbonGallery('tableDrawTable', ctx).command?.pressed).toBe(false);
		buildRibbonGallery('tableEraser', ctx).command!.canvasTool!.end();
		expect(ctx.tablePen!.tool()).toBeNull();
		expect(changed).toHaveBeenCalledTimes(3);
	});

	it('draws with the pen, and erases', () => {
		const ctx = context();
		ctx.tablePen!.set({ dash: 'dash', weight: 3, color: '#c00000' });
		const drawn = cells(
			applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, action([0.25, 0, 0.25, 1])),
		);
		expect(drawn.columns).toEqual([0.25, 0.25, 0.5]);
		expect(drawn.rows[0]!.cells[0]!.style).toMatchObject({
			borderRightWidth: 4,
			borderRightColor: '#c00000',
			borderRightDash: 'dash',
		});
		const erased = cells(
			applyRibbonGalleryItem('tableEraser', 'stroke', ctx, action([0.5, 0.2, 0.5, 0.2])),
		);
		expect(erased.rows[0]!.cells[0]!.gridSpan).toBe(2);
	});

	it('counts the columns of a right-to-left table from the right', () => {
		const ctx = context(table(true));
		const { columns } = cells(
			applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, action([0.1, 0, 0.1, 1])),
		);
		expect(columns[1]).toBeCloseTo(0.4);
		expect(columns[2]).toBeCloseTo(0.1);
	});

	it('changes any table on the slide, but not a locked one or a broken stroke', () => {
		const other = table(false, 't2');
		const ctx = { ...context(), activeSlide: { elements: [table(), other] } as PptxSlide };
		const stroke = action([0.25, 0, 0.25, 1], 't2');
		expect(cells(applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, stroke)).id).toBe('t2');
		other.locks = { noSelect: true };
		expect(applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, stroke)).toBeNull();
		for (const broken of [
			undefined,
			'{',
			'null',
			'{}',
			action([1, 2]),
			action([0, 0, 1, 1], 'x'),
		]) {
			expect(applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, broken)).toBeNull();
		}
	});
});

describe('Draw Table beside the tables', () => {
	const pick = (value: unknown, ctx = context()) =>
		applyRibbonGalleryItem('tableDrawTable', 'stroke', ctx, JSON.stringify(value));

	it('makes one cell outlined with the pen', () => {
		const ctx = context();
		ctx.tablePen!.set({ dash: 'dash', weight: 3, color: '#c00000' });
		const result = pick({ rect: [10, 20, 100, 50], tables: { t1: 400 } }, ctx);
		if (result?.kind !== 'insertElement') throw new Error('expected a new table');
		const { tableData, ...frame } = result.element as TablePptxElement;
		expect(frame).toMatchObject({ x: 5, y: 10, width: 50, height: 25 });
		expect(frame.id).not.toBe('t1');
		expect(tableData!.rows[0]!.cells[0]!.style).toMatchObject({
			borderLeftWidth: 4,
			borderBottomColor: '#c00000',
			borderTopDash: 'dash',
		});
	});

	it.each([
		{ rect: [0, 0, 10], tables: { t1: 200 } },
		{ rect: [0, 0, 10, 0], tables: { t1: 200 } },
		{ rect: [0, 0, 10, 10], tables: { t1: 0 } },
		{ rect: [0, 0, 10, 10], tables: { other: 200 } },
		{ rect: [0, 0, 10, 10] },
	])('ignores %j', (value) => {
		expect(pick(value)).toBeNull();
	});
});
