// Form controls that do not size with cells. Their boxes are in pixels at 100%.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { beforeEach, describe, expect, it } from 'vitest';
import { anchorToPixelBox, type PixelBox } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import type { FormControlObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';
import type { EditSession } from './types';

const bytes = new Uint8Array(
	readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shapes.xlsx')),
);
const named = (book: Workbook, name: string): FormControlObject => {
	const found = book.sheets[0]?.drawings.find(
		(d): d is FormControlObject => d.kind === 'formControl' && d.name === name,
	);
	if (!found) throw new Error(`No control ${name}`);
	return found;
};
const boxOf = (book: Workbook, name: string): PixelBox => {
	const sheet = book.sheets[0]!;
	const grid = createGridMetrics(sheet, { zoom: 100 });
	const { x, y, w, h } = anchorToPixelBox(sheet, named(book, name).anchor, grid, 0);
	return { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) };
};

let book: Workbook;
let edit: EditSession;
beforeEach(async () => {
	book = await loadXlsx(bytes);
	edit = createEditSession(book);
});

describe('how a form control goes with the cells', () => {
	it('is read from the file: a check box moves only, a button does both', () => {
		expect(named(book, 'Check Box 1').editAs).toBe('oneCell');
		expect(named(book, 'Button 6').editAs).toBeUndefined();
	});

	it.each<[string, (row: number) => void]>([
		['rows are inserted', (row) => edit.insertRows(0, row, 2)],
		['a row is deleted', (row) => edit.deleteRows(0, row, 1)],
		['a row gets taller', (row) => edit.setRowHeight(0, [row], 60)],
		['a row is hidden', (row) => edit.setHidden(0, 'row', [row], true)],
		['columns get wider', () => edit.setColumnWidth(0, [1], 40)],
	])('keeps the size of a check box when %s in it', async (_what, change) => {
		const before = boxOf(book, 'Check Box 1');
		change(named(book, 'Check Box 1').anchor.from.row + 1);
		const after = boxOf(book, 'Check Box 1');
		expect(after).toEqual(before);
		expect(boxOf(await loadXlsx(await saveXlsx(book)), 'Check Box 1')).toEqual(after);
		edit.undo();
		expect(boxOf(book, 'Check Box 1')).toEqual(before);
		edit.redo();
		expect(boxOf(book, 'Check Box 1')).toEqual(after);
	});

	it('moves a check box with the rows above it and stretches a button', () => {
		const check = boxOf(book, 'Check Box 1');
		const button = boxOf(book, 'Button 6');
		edit.setRowHeight(0, [0], 60);
		const moved = boxOf(book, 'Check Box 1');
		expect(moved.y).toBeGreaterThan(check.y);
		expect(moved).toEqual({ ...check, y: moved.y });
		edit.setRowHeight(0, [named(book, 'Button 6').anchor.from.row + 1], 60);
		expect(boxOf(book, 'Button 6').h).toBeGreaterThan(button.h);
	});

	it('leaves one that does not move where it is', () => {
		named(book, 'Check Box 1').editAs = 'absolute';
		const before = boxOf(book, 'Check Box 1');
		edit.insertRows(0, 0, 3);
		edit.setColumnWidth(0, [0], 40);
		expect(boxOf(book, 'Check Box 1')).toEqual(before);
		edit.undo();
		edit.undo();
		expect(named(book, 'Check Box 1').anchor.from.row).toBe(15);
	});
});
