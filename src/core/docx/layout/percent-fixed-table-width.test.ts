import { describe, expect, it } from 'vitest';
import {
	createDocument,
	eighthPoints,
	signedTwips,
	twips,
	type DocumentModel,
	type Table,
	type TableCell,
} from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';

const measurer = createFakeMeasurer();
const COLUMN_TWIPS = 9360;
const rule = { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' } as const;
const allBorders = {
	top: rule,
	left: rule,
	bottom: rule,
	right: rule,
	insideH: rule,
	insideV: rule,
};

interface Options {
	compatibilityMode?: number;
	widthPercent?: number;
	indent?: boolean;
	grid?: number[];
	alignment?: Table['alignment'];
	borders?: boolean;
	percentCells?: boolean;
}

/**
 * A one-row fixed table with a percentage width in a 624 px (9360 twip) text column, the default
 * 108 twip cell margins and its grid's cells: the left and right edges of its cell geometry and the
 * grid width (the cells without their outer half strokes), in twips from the column's left edge.
 */
function layoutFixedTable(options: Options = {}) {
	const { compatibilityMode = 15, widthPercent = 1, indent = true, grid = [3000, 3000] } = options;
	const gridTotal = grid.reduce((sum, width) => sum + width, 0);
	const cells = grid.map((width, index): TableCell => ({
		paragraphs: [{ type: 'paragraph', id: `p${index}`, runs: [{ text: 'a' }] }],
		...(options.percentCells ? { widthPercent: width / gridTotal } : { widthTwips: twips(width) }),
	}));
	const table: Table = {
		type: 'table',
		id: 't',
		layout: 'fixed',
		widthPercent,
		...(indent ? { indentTwips: signedTwips(0) } : {}),
		...(options.alignment ? { alignment: options.alignment } : {}),
		...(options.borders ? { borders: allBorders } : {}),
		grid: grid.map((width) => twips(width)),
		rows: [cells],
	};
	const model: DocumentModel = { ...createDocument(), compatibilityMode, blocks: [table] };
	const box = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
	if (box.kind !== 'table') throw new Error('Expected a table');
	const geometry = box.rows[0]!.geometry!;
	const first = geometry[0]!;
	const last = geometry.at(-1)!;
	const strokes = ((first.borders?.left?.widthPx ?? 0) + (last.borders?.right?.widthPx ?? 0)) / 2;
	const left = ((box.xPx ?? 0) + first.xPx) * 15;
	const right = ((box.xPx ?? 0) + last.xPx + last.widthPx) * 15;
	return { left, right, gridWidth: right - left - strokes * 15 };
}

describe('a fixed table with a percentage width', () => {
	// R-pct-fixe-15 D/J: Word scales the authored grid to the share of the text column, minus the
	// half outer strokes (here 0.5 pt rules) the percentage width keeps inside it.
	it('scales its grid to the share of the column less its outer half strokes from mode 15', () => {
		expect(layoutFixedTable({ borders: true }).gridWidth).toBeCloseTo(COLUMN_TWIPS - 10);
		expect(layoutFixedTable({ borders: true, widthPercent: 0.8 }).gridWidth).toBeCloseTo(
			0.8 * (COLUMN_TWIPS - 10),
		);
	});
	// R-pct-fixe-11 A-D, J, M-87: before mode 15 the share is of the column plus the outer cell
	// margins, so the cells' text spans it.
	it('takes the share of the column plus the outer cell margins before mode 15', () => {
		const mode11 = (widthPercent: number, indent = true) => {
			const { left, right } = layoutFixedTable({ compatibilityMode: 11, widthPercent, indent });
			return right - left;
		};
		expect(mode11(1)).toBeCloseTo(COLUMN_TWIPS + 216);
		expect(mode11(0.8)).toBeCloseTo(0.8 * (COLUMN_TWIPS + 216));
		expect(mode11(1, false)).toBeCloseTo(COLUMN_TWIPS + 216);
	});

	// #1094: a 100 % table whose grid already fills the column (2000 + 5360 + 2000 twips). Word 16
	// keeps the whole column for a table without left and right borders.
	describe('without outer borders (#1094)', () => {
		const grid = [2000, 5360, 2000];
		it('a: right-aligned with twip cells, spans the whole column', () => {
			const { left, right } = layoutFixedTable({ grid, alignment: 'right' });
			expect(left).toBeCloseTo(0);
			expect(right).toBeCloseTo(COLUMN_TWIPS);
		});
		it('b: left-aligned with twip cells, spans the whole column', () => {
			const { left, right } = layoutFixedTable({ grid });
			expect(left).toBeCloseTo(0);
			expect(right).toBeCloseTo(COLUMN_TWIPS);
		});
		it('c: right-aligned with percentage cells, spans the whole column', () => {
			const { left, right } = layoutFixedTable({ grid, alignment: 'right', percentCells: true });
			expect(left).toBeCloseTo(0);
			expect(right).toBeCloseTo(COLUMN_TWIPS);
		});
		it('d: with 0.5 pt borders keeps the half strokes inside the column', () => {
			const { left, right, gridWidth } = layoutFixedTable({
				grid,
				alignment: 'right',
				borders: true,
			});
			expect(gridWidth).toBeCloseTo(COLUMN_TWIPS - 10);
			expect(left).toBeCloseTo(0);
			expect(right).toBeCloseTo(COLUMN_TWIPS);
		});
	});
});
