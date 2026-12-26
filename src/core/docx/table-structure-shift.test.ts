// Delete Cells > Shift cells up, Insert Cells > Shift cells down and the formatting of new cells,
// against what Word 16 saved for the same edits (Cell.Delete, Selection.InsertCells,
// Selection.InsertColumns/InsertColumnsRight, Cell.Split, probed through COM).
import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import { insertColumn, insertRow } from './table-structure';
import { splitCell } from './table-structure-split';
import { deleteCellsShiftUp, insertCellsShiftDown } from './table-structure-shift';
import type { IdFactory } from './table-structure-cells';
import { twips } from './units';

let serial = 0;
const newId: IdFactory = () => `n${++serial}`;
const cell = (...texts: string[]): TableCell => ({
	paragraphs: texts.map((text) => ({ type: 'paragraph', id: `p${++serial}`, runs: [{ text }] })),
	widthTwips: twips(2000),
});
const grid3x3 = (patch?: (rows: TableCell[][]) => void): Table => {
	const rows = [1, 2, 3].map((r) => [1, 2, 3].map((c) => cell(`r${r}c${c}`)));
	patch?.(rows);
	return { type: 'table', id: 't', grid: [2000, 2000, 2000].map(twips), rows };
};
const texts = (table: Table | undefined) =>
	table?.rows.map((row) =>
		row.map((c) => c.paragraphs.map((p) => p.runs.map((run) => run.text).join('')).join('/')),
	);

describe('shifting cells like Word', () => {
	it('deletes two cells of a column with shift up', () => {
		const next = deleteCellsShiftUp(
			grid3x3(),
			{ firstRow: 0, lastRow: 1, firstCol: 1, lastCol: 1 },
			newId,
		);
		expect(texts(next)).toEqual([
			['r1c1', 'r3c2', 'r1c3'],
			['r2c1', '', 'r2c3'],
			['r3c1', '', 'r3c3'],
		]);
	});

	it('deletes a block of a row with shift up', () => {
		const next = deleteCellsShiftUp(
			grid3x3(),
			{ firstRow: 1, lastRow: 1, firstCol: 0, lastCol: 1 },
			newId,
		);
		expect(texts(next)).toEqual([
			['r1c1', 'r1c2', 'r1c3'],
			['r3c1', 'r3c2', 'r2c3'],
			['', '', 'r3c3'],
		]);
	});

	it('inserts two cells with shift down, adding rows for what falls off', () => {
		// Word 16 adds a single row here and loses r3c2; a row per shifted cell keeps it.
		const next = insertCellsShiftDown(
			grid3x3(),
			{ firstRow: 0, lastRow: 1, firstCol: 1, lastCol: 1 },
			newId,
		);
		expect(texts(next)).toEqual([
			['r1c1', '', 'r1c3'],
			['r2c1', '', 'r2c3'],
			['r3c1', 'r1c2', 'r3c3'],
			['', 'r2c2', ''],
			['', 'r3c2', ''],
		]);
	});

	it('refuses to shift through a vertical merge', () => {
		const table = grid3x3((rows) => {
			rows[0]![0]!.verticalMerge = 'restart';
			rows[1]![0]!.verticalMerge = 'continue';
		});
		expect(
			deleteCellsShiftUp(table, { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0 }, newId),
		).toBeUndefined();
	});
});

describe('formatting of new cells like Word', () => {
	const shaded = () =>
		grid3x3((rows) => {
			const c = rows[0]![1]!;
			c.shadingFill = 'FFFF00';
			c.noWrap = true;
			c.verticalAlign = 'center';
			c.paragraphs[0]!.align = 'center';
		});

	it('copies the whole cell formatting into a row inserted above', () => {
		const next = insertRow(shaded(), 0, 'above', newId);
		const added = next?.rows[0]?.[1];
		expect(added).toMatchObject({ shadingFill: 'FFFF00', noWrap: true, verticalAlign: 'center' });
		expect(added?.paragraphs[0]?.align).toBe('center');
	});

	it('gives a column inserted inside the table the shading and paragraph formatting of the cell after it', () => {
		const left = insertColumn(shaded(), 1, 'left', newId);
		const added = left?.rows[0]?.[1];
		expect(added?.shadingFill).toBe('FFFF00');
		expect(added?.noWrap).toBeUndefined();
		expect(added?.paragraphs[0]?.align).toBe('center');
		const right = insertColumn(shaded(), 1, 'right', newId);
		expect(right?.rows[0]?.[2]?.shadingFill).toBeUndefined();
		expect(right?.rows[0]?.[2]?.paragraphs[0]?.align).toBeUndefined();
	});

	it('gives a column added at the edge the shading of the edge cell', () => {
		const table = grid3x3((rows) => {
			rows[0]![2]!.shadingFill = 'FFFF00';
			rows[0]![2]!.noWrap = true;
		});
		const added = insertColumn(table, 2, 'right', newId)?.rows[0]?.[3];
		expect(added?.shadingFill).toBe('FFFF00');
		expect(added?.noWrap).toBeUndefined();
	});

	it('deals the paragraphs of a split cell over its new columns', () => {
		const table = grid3x3((rows) => {
			rows[0]![0] = cell('p1', 'p2', 'p3', 'p4');
		});
		expect(texts(splitCell(table, 0, 0, 1, 3, newId))?.[0]?.slice(0, 3)).toEqual([
			'p1/p2',
			'p3',
			'p4',
		]);
		expect(texts(splitCell(table, 0, 0, 1, 2, newId))?.[0]?.slice(0, 2)).toEqual([
			'p1/p2',
			'p3/p4',
		]);
		expect(texts(splitCell(table, 0, 0, 2, 2, newId))?.[0]?.slice(0, 2)).toEqual([
			'p1/p2',
			'p3/p4',
		]);
		expect(texts(splitCell(table, 0, 0, 2, 1, newId))?.[0]?.[0]).toBe('p1/p2/p3/p4');
		expect(
			texts(splitCell(table, 0, 0, 1, 2, newId, { keepParagraphsInFirstCell: true }))?.[0]?.slice(
				0,
				2,
			),
		).toEqual(['p1/p2/p3/p4', '']);
	});
});
