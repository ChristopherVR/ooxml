import { describe, expect, it } from 'vitest';
import { tableGrid } from '../table-grid';
import { pastedTable, type PastedCell, type PastedRow } from './pasted-table';

const cell = (text: string, extra: Partial<PastedCell<string>> = {}): PastedCell<string> => ({
	data: {},
	colSpan: 1,
	rowSpan: 1,
	content: [text],
	...extra,
});
const row = (...cells: PastedCell<string>[]): PastedRow<string> => ({ data: {}, cells });

/** The rows as text: a merge that goes on is `|`, a cell that fills up `-`, `:n` a wide one. */
function shape({ table, sources }: ReturnType<typeof pastedTable<string>>): string[] {
	return table.rows.map((cells) =>
		cells
			.map((each) => {
				const text = each.verticalMerge === 'continue' ? '|' : sources.get(each)?.content.join('+');
				return (text ?? '-') + (each.gridSpan ? `:${each.gridSpan}` : '');
			})
			.join(' '),
	);
}

describe('a pasted table in the model', () => {
	it('merges cells, clips rows down and fills up short rows', () => {
		const pasted = pastedTable('t', {}, [
			row(cell('a', { colSpan: 2, rowSpan: 9 }), cell('b')),
			row(cell('c'), cell('d')),
			row(),
		]);
		expect(shape(pasted)).toEqual(['a:2 b -', '|:2 c d', '|:2 - -']);
		expect(pasted.plain).toBe(false);
		expect(tableGrid(pasted.table)?.columns).toBe(4);
	});

	it('has the columns that cells, columns and the table say, and leaves open the others', () => {
		const wide = (widthTwips: number, colSpan = 1) => cell('x', { data: { widthTwips }, colSpan });
		const known = pastedTable('t', {}, [
			row(wide(3000, 2), wide(500)),
			row(wide(1000), cell('y'), cell('z')),
		]);
		expect(known.table.grid).toEqual([1000, 2000, 500]);
		expect(known.table.rows[1]!.map(({ widthTwips }) => widthTwips)).toEqual([1000, 2000, 500]);
		expect(known.table.layout).toBeUndefined();
		const open = pastedTable('t', { widthTwips: 4000 }, [row(wide(1000), cell('y'), cell('z'))]);
		expect(open.table.grid).toEqual([1000, 1500, 1500]);
		expect(open.table.layout).toBe('autofit');
		expect(open.table.rows[0]!.map(({ widthTwips }) => widthTwips)).toEqual([
			1000,
			undefined,
			undefined,
		]);
		const columns = pastedTable('t', { grid: [700, 900] }, [row(cell('a'), cell('b'))]);
		expect(columns.table.rows[0]!.map(({ widthTwips }) => widthTwips)).toEqual([700, 900]);
	});

	it('leaves out columns only where the source does', () => {
		const { table, plain } = pastedTable('t', {}, [
			row(cell('a'), cell('b'), cell('c')),
			{ data: { gridBefore: 1, widthBeforeTwips: 500 }, cells: [cell('d'), cell('e')] },
			{ data: { gridAfter: 2 }, cells: [cell('f')] },
		]);
		expect(table.rows.map((cells) => cells.length)).toEqual([3, 2, 1]);
		expect(table.rowProperties).toEqual([
			{},
			{ gridBefore: 1, widthBeforeTwips: 500 },
			{ gridAfter: 2 },
		]);
		expect(plain).toBe(false);
	});

	it("keeps a style the document has, and else makes its look the table's own", () => {
		const line = { style: 'single', sizeEighthPoints: 4, color: 'auto' } as never;
		const data = {
			style: 'Report',
			look: { firstRow: true },
			alignment: 'center' as const,
			styled: { indentTwips: 90, cellMargins: { left: 108 as never } },
			cellSpacing: 'nil' as const,
		};
		const rows = [
			row(
				cell('a', {
					data: {
						borders: { top: { style: 'nil' } },
						styled: { shadingFill: 'FFEEAA', borders: { top: line, left: line } },
					},
				}),
			),
		];
		const styles = { styles: { Report: { name: 'Report', type: 'table' } }, warnings: [] };
		const kept = pastedTable('t', data, rows, styles as never).table;
		expect(kept).toMatchObject({ style: 'Report', look: { firstRow: true }, alignment: 'center' });
		expect(kept).not.toHaveProperty('indentTwips');
		expect(kept.rows[0]![0]).toEqual({ paragraphs: [], borders: { top: { style: 'nil' } } });
		const { table } = pastedTable('t', data, rows);
		expect(table).not.toHaveProperty('style');
		expect(table).toMatchObject({ indentTwips: 90, cellMargins: { left: 108 } });
		expect(table.rows[0]![0]).toMatchObject({
			shadingFill: 'FFEEAA',
			borders: { top: { style: 'nil' }, left: line },
		});
	});

	it('stays within the columns of Word and loses no text', () => {
		const wide = pastedTable('t', {}, [
			row(...Array.from({ length: 70 }, (_, at) => cell(String(at)))),
			row(cell('w', { colSpan: 63 }), cell('v', { colSpan: 63 })),
		]);
		expect(wide.table.grid).toHaveLength(63);
		expect(wide.table.rows.map((cells) => cells.length)).toEqual([63, 63]);
		expect(shape(wide)[0]!.endsWith('61 62+63+64+65+66+67+68+69')).toBe(true);
		expect(shape(wide)[1]!.startsWith('w v -')).toBe(true);
	});

	it('does not make cells for the empty rows of a page without end', () => {
		const rows = [
			row(...Array.from({ length: 63 }, () => cell('x', { rowSpan: 32_767 }))),
			...Array.from({ length: 30_000 }, () => row()),
		];
		const { table } = pastedTable('t', {}, rows);
		expect(table.rows.reduce((sum, cells) => sum + cells.length, 0)).toBe(63 + 30_000);
		expect(table.rowProperties![1]).toEqual({ gridAfter: 62 });
	});
});
