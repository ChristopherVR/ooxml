import { describe, expect, it } from 'vitest';

import { CELL_LINE_KEYS } from '../../../index';
import type { PptxTableData, ShapePptxElement, TablePptxElement } from '../../../index';
import { setShapeAdjustments, shapeAdjustments } from '../../tools/adjustment-tools';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { formatTableCells, setCellBorder, setCellMargin } from '../../tools/table-cell-format';
import { createShapeElement } from '../../../core/builders/sdk/ElementFactory';
import { createTestToolContext, makeTablePresentation } from '../helpers/create-test-pptx';

const grid = (rows: number, columns: number): PptxTableData => ({
	columnWidths: Array.from({ length: columns }, () => 1 / columns),
	rows: Array.from({ length: rows }, () => ({
		cells: Array.from({ length: columns }, () => ({ text: '' })),
	})),
});

describe('table cell borders and margins', () => {
	it('sets a shared line on both cells', () => {
		const data = grid(2, 2);
		setCellBorder(data, 0, 0, 'right', { color: '#FF0000', weight: 3, dash: 'dash' });
		expect(data.rows[0]?.cells[0]?.style).toMatchObject({
			borderRightWidth: 4,
			borderRightColor: '#FF0000',
			borderRightDash: 'dash',
		});
		expect(data.rows[0]?.cells[1]?.style).toMatchObject({
			borderLeftWidth: 4,
			borderLeftColor: '#FF0000',
			borderLeftDash: 'dash',
		});
		expect(data.rows[1]?.cells[0]?.style).toBeUndefined();
	});

	it('follows the edge of a merged cell', () => {
		const data = grid(2, 3);
		const row = data.rows[0]?.cells;
		if (row?.[0] && row[1]) {
			row[0].gridSpan = 2;
			row[1].hMerge = true;
		}
		setCellBorder(data, 0, 0, 'right', { weight: 1 });
		setCellBorder(data, 0, 0, 'bottom', { weight: 1 });
		expect(row?.[2]?.style?.borderLeftWidth).toBeDefined();
		expect(data.rows[1]?.cells.map((cell) => cell.style?.borderTopWidth !== undefined)).toEqual([
			true,
			true,
			false,
		]);
		expect(() => setCellBorder(data, 0, 1, 'top', { weight: 1 })).toThrow('merged');
	});

	it('removes a line and a custom dash', () => {
		const data = grid(1, 1);
		const cell = data.rows[0]?.cells[0];
		if (cell)
			cell.style = {
				borderTopWidth: 2,
				borderTopDashSegments: [{ dash: 1, space: 1 }],
				borderDiagUpWidth: 1,
				borderDiagUpColor: '#000000',
			} as NonNullable<typeof cell.style>;
		setCellBorder(data, 0, 0, 'top', { none: true });
		setCellBorder(data, 0, 0, 'diagonalUp', { none: true });
		expect(cell?.style).toMatchObject({ borderTopWidth: 0, borderTopColor: 'transparent' });
		expect(cell?.style?.borderTopDashSegments).toBeUndefined();
		expect(cell?.style?.borderDiagUpWidth).toBeUndefined();
		expect(() => setCellBorder(data, 0, 0, 'diagonalUp', { dash: 'dash' })).toThrow('no dash');
	});

	it('draws a removed line again from a weight or a colour alone', () => {
		const data = grid(1, 1);
		for (const edge of ['top', 'diagonalDown'] as const) {
			for (const line of [{ weight: 3 }, { color: '#FF0000' }]) {
				setCellBorder(data, 0, 0, edge, { none: true });
				setCellBorder(data, 0, 0, edge, line);
				const keys = CELL_LINE_KEYS[edge];
				expect(data.rows[0]?.cells[0]?.style).toMatchObject({
					[keys.width]: pointsToPixels(line.weight ?? 1),
					[keys.color]: line.color ?? '#000000',
				});
			}
		}
	});

	it('sets margins in points and returns one to the default', () => {
		const data = grid(1, 1);
		setCellMargin(data, 0, 0, 'left', 9);
		expect(data.rows[0]?.cells[0]?.style?.marginLeft).toBe(12);
		setCellMargin(data, 0, 0, 'left', null);
		expect(data.rows[0]?.cells[0]?.style?.marginLeft).toBeUndefined();
	});

	it('checks every cell before it changes one', () => {
		const pptxData = makeTablePresentation();
		const table = pptxData.slides[0]?.elements[0] as TablePptxElement;
		const before = structuredClone(table.tableData);
		const params = { slideIndex: 0, elementId: 'tbl-0', margins: { top: 5 } };
		expect(() =>
			formatTableCells(
				{ pptxData },
				{
					...params,
					cells: [
						{ row: 0, col: 0 },
						{ row: 99, col: 0 },
					],
				},
			),
		).toThrow('Row 99');
		expect(table.tableData).toEqual(before);
		expect(formatTableCells({ pptxData }, params).result.formattedCount).toBeGreaterThan(1);
		expect(() => formatTableCells({ pptxData }, { slideIndex: 0, elementId: 'tbl-0' })).toThrow();
	});

	it('keeps points through the pixel model', () => {
		for (const points of [0.25, 0.75, 1, 3.6, 7.2, 1584])
			expect(pixelsToPoints(pointsToPixels(points))).toBeCloseTo(points, 4);
	});
});

describe('shape adjustments', () => {
	it('changes one guide and keeps the others', async () => {
		const ctx = await createTestToolContext(1);
		const shape = createShapeElement('rightArrow') as ShapePptxElement;
		ctx.pptxData.slides[0]?.elements.push(shape);
		const names = shapeAdjustments(shape).map(({ name }) => name);
		expect(names).toEqual(['adj1', 'adj2']);
		const { result } = setShapeAdjustments(ctx, {
			slideIndex: 0,
			elementId: shape.id,
			adjustments: { adj2: 30_000 },
		});
		expect(result.adjustments[1]).toEqual({ name: 'adj2', value: 30_000 });
		expect(shape.shapeAdjustments).toEqual({ adj2: 30_000 });
	});

	it('refuses a guide the preset does not have', async () => {
		const ctx = await createTestToolContext(1);
		const shape = createShapeElement('rect') as ShapePptxElement;
		ctx.pptxData.slides[0]?.elements.push(shape);
		const set = (adjustments: Record<string, number>) =>
			setShapeAdjustments(ctx, { slideIndex: 0, elementId: shape.id, adjustments });
		expect(() => set({ adj: 1 })).toThrow('no adjustments');
		shape.shapeType = 'roundRect';
		expect(() => set({ __proto__x: 1 })).toThrow('Unknown adjustment');
	});
});
