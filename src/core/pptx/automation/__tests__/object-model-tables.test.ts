import { describe, expect, it } from 'vitest';

import {
	PresentationSession,
	type RequestContext,
	type Table,
	type TableCell,
} from '../object-model/index';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const letters = [
	['a', 'b', 'c'],
	['d', 'e', 'f'],
	['g', 'h', 'i'],
];

/** A session with a table, and a way to work on it from the saved file. */
async function withTable() {
	const session = new PresentationSession(await createTestPptxBytes(1));
	const shapes = (context: RequestContext) => context.presentation.slides.getItemAt(0).shapes;
	const id = await session.run(async (context) => {
		const shape = shapes(context).addTable(3, 3, { values: letters });
		shape.load('id');
		await context.sync();
		return shape.id;
	});
	const edit = <T>(batch: (table: Table, context: RequestContext) => T | Promise<T>) =>
		session.run((context) => batch(shapes(context).getItem(id).getTable(), context));
	return { session, edit };
}
const place = ({ rowIndex, columnIndex, rowCount, columnCount }: TableCell) => [
	rowIndex,
	columnIndex,
	rowCount,
	columnCount,
];

describe('merged table cells', () => {
	it('merges an area and lists it after a save', async () => {
		const { session, edit } = await withTable();
		await edit((table) => {
			table.getCellOrNullObject(0, 1).font.bold = true;
			table.mergeCells(0, 0, 2, 2);
		});
		await edit(async (table, context) => {
			const areas = table.getMergedAreas();
			areas.load(
				'items/text, items/rowIndex, items/columnIndex, items/rowCount, items/columnCount',
			);
			const count = areas.getCount();
			const covered = table.getCellOrNullObject(1, 1);
			const other = areas.getItemAtOrNullObject(2, 2);
			const found = areas.getItemAtOrNullObject(0, 0).load('text, font/bold');
			await context.sync();
			expect(count.value).toBe(1);
			expect(areas.items.map(place)).toEqual([[0, 0, 2, 2]]);
			expect(found.text).toBe('a\nb\nd\ne');
			// Only the text of the second cell is bold.
			expect(found.font.bold).toBeNull();
			expect(covered.isNullObject).toBe(true);
			expect(other.isNullObject).toBe(true);
		});
		expect(session.undo()).toBe(true);
		await edit(async (table, context) => {
			table.load('values');
			await context.sync();
			expect(table.values).toEqual(letters);
		});
	});

	it('splits a cell and keeps the rest of the table in place', async () => {
		const { edit } = await withTable();
		await edit((table) => table.getCellOrNullObject(1, 1).split(2, 3));
		await edit(async (table, context) => {
			table.load('rowCount, columnCount, values');
			const areas = table.getMergedAreas();
			areas.load('items/rowIndex, items/columnIndex, items/rowCount, items/columnCount');
			await context.sync();
			expect([table.rowCount, table.columnCount]).toEqual([4, 5]);
			expect(table.values[1]).toEqual(['d', 'e', '', '', 'f']);
			expect(areas.items.map(place)).toEqual([
				[0, 1, 1, 3],
				[1, 0, 2, 1],
				[1, 4, 2, 1],
				[3, 1, 1, 3],
			]);
		});
	});

	it('resizes a cell, and takes it apart with 1 and 1', async () => {
		const { edit } = await withTable();
		await edit((table) => {
			table.getCellOrNullObject(0, 0).resize(1, 3);
			table.getCellOrNullObject(0, 0).resize(1, 2);
		});
		await edit(async (table, context) => {
			const cell = table.getCellOrNullObject(0, 0).load('text, columnCount');
			await context.sync();
			expect([cell.text, cell.columnCount]).toEqual(['a\nb\nc', 2]);
			cell.resize(1, 1);
			const areas = table.getMergedAreas().getCount();
			await context.sync();
			expect(areas.value).toBe(0);
		});
	});

	it.each<[string, (table: Table) => void]>([
		['cuts through', (table) => table.mergeCells(0, 1, 2, 1)],
		['outside the table', (table) => table.mergeCells(2, 0, 2, 1)],
		['whole number from 1', (table) => table.mergeCells(0, 0, 0, 1)],
		['from 1 to 100', (table) => table.getCellOrNullObject(2, 2).split(101, 1)],
		[
			'not supported',
			(table) => (table.getMergedAreas() as never as { getItem(): void }).getItem(),
		],
	])('refuses an edit: %s', async (message, run) => {
		const { session, edit } = await withTable();
		await edit((table) => table.mergeCells(0, 0, 1, 2));
		const before = session.bytes;
		await expect(edit(run)).rejects.toThrow(message);
		expect(session.bytes).toBe(before);
	});
});
