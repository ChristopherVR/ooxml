import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { peer, sync } from './test-support/peers';

function pair(first: number, second: number) {
	const a = peer(createWorkbook({ sheets: ['One', 'Two'] }), undefined, first);
	const b = peer(createWorkbook(), a, second);
	b.edit.setCellInput(0, 0, 0, '123');
	b.edit.setCellInput(1, 1, 0, '=One!A1');
	b.edit.setDefinedName({ name: 'Amount', formula: 'One!$A$1' });
	b.edit.setCellInput(1, 2, 0, '=Amount');
	b.edit.setCellInput(1, 3, 0, '="Other!A1"');
	sync(a, b);
	a.edit.renameSheet(0, 'Other');
	b.edit.deleteSheet(0);
	sync(a, b);
	return { a, b };
}

function check(book: Workbook, name = 'One') {
	const two = book.sheets.find((sheet) => sheet.name === 'Two')!;
	expect(getCell(two, 1, 0)).toMatchObject({ formula: name + '!A1', value: 123 });
	expect(book.definedNames.find((entry) => entry.name === 'Amount')?.formula).toBe(name + '!$A$1');
	expect(getCell(two, 2, 0)).toMatchObject({ formula: 'Amount', value: 123 });
	expect(getCell(two, 3, 0)?.formula).toBe('"Other!A1"');
}

describe.each([
	[1, 2],
	[2, 1],
])('restored sheet references (%i, %i)', (first, second) => {
	it('follows the restored sheet through Undo, Redo and save', async () => {
		const { a, b } = pair(first, second);
		expect(b.room.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) {
			check(p.edit.workbook);
			check(readSharedWorkbook(p.doc));
			check(await loadXlsx(await saveXlsx(p.edit.workbook)));
		}
		for (const run of [a.room.undo, a.room.redo]) {
			run();
			sync(a, b);
			check(a.edit.workbook);
			check(b.edit.workbook);
		}
		expect(b.room.redo()).toBe(true);
		sync(a, b);
		expect(b.edit.workbook.sheets).toHaveLength(1);
		expect(b.room.undo()).toBe(true);
		sync(a, b);
		check(a.edit.workbook);
		check(b.edit.workbook);
	});
	it.each(['One', 'Other'])(
		'keeps a new reference to a different sheet called %s',
		async (name) => {
			const { a, b } = pair(first, second);
			const c = peer(createWorkbook(), a, 0);
			c.edit.addSheet(name);
			c.edit.setCellInput(1, 0, 0, '999');
			c.edit.setCellInput(0, 4, 0, '=' + name + '!A1');
			sync(a, b, c);
			function removed(book: Workbook) {
				const two = book.sheets[0]!;
				expect(book.definedNames.find((n) => n.name === 'Amount')?.formula).toBe('#REF!');
				expect(getCell(two, 1, 0)).toMatchObject({ formula: '#REF!', value: { error: '#REF!' } });
				expect(getCell(two, 2, 0)?.value).toEqual({ error: '#REF!' });
				expect(getCell(two, 4, 0)?.value).toBe(999);
			}
			for (const p of [a, b, c]) {
				removed(p.edit.workbook);
				removed(await loadXlsx(await saveXlsx(p.edit.workbook)));
			}
			expect(b.room.undo()).toBe(true);
			sync(a, b, c);
			for (const p of [a, b, c]) {
				const book = p.edit.workbook;
				const expected = name === 'One' ? "'One (2)'" : 'One';
				check(book, expected);
				check(await loadXlsx(await saveXlsx(book)), expected);
				const two = book.sheets.find((sheet) => sheet.name === 'Two')!;
				expect(getCell(two, 4, 0)).toMatchObject({ formula: name + '!A1', value: 999 });
			}
			expect(b.room.redo()).toBe(true);
			sync(a, b, c);
			for (const p of [a, b, c]) removed(p.edit.workbook);
			expect(b.room.undo()).toBe(true);
			sync(a, b, c);
			check(c.edit.workbook, name === 'One' ? "'One (2)'" : 'One');
		},
	);
	it('accepts a replacement entered in the old cell against a reused name', () => {
		const { a, b } = pair(first, second);
		const c = peer(createWorkbook(), a, 3);
		c.edit.addSheet('Other');
		c.edit.setCellInput(1, 0, 0, '123');
		c.edit.setCellInput(0, 1, 0, '=Other!A1');
		c.edit.setDefinedName({ name: 'Amount', formula: 'Other!$A$1' });
		sync(a, b, c);
		b.room.undo();
		sync(a, b, c);
		c.edit.setCellInput(2, 0, 0, '456');
		sync(a, b, c);
		for (const p of [a, b, c]) {
			const two = p.edit.workbook.sheets[1]!;
			expect(getCell(two, 1, 0)).toMatchObject({ formula: 'Other!A1', value: 456 });
			expect(getCell(two, 2, 0)?.value).toBe(456);
		}
	});
	it('leaves explicit cell and name edits alone', () => {
		const { a, b } = pair(first, second);
		a.edit.setCellInput(0, 1, 0, '=6*7');
		a.edit.setDefinedName({ name: 'Amount', formula: '67' });
		sync(a, b);
		expect(b.room.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) {
			const two = p.edit.workbook.sheets[1]!;
			expect(getCell(two, 1, 0)).toMatchObject({ formula: '6*7', value: 42 });
			expect(getCell(two, 2, 0)?.value).toBe(67);
		}
	});
});
