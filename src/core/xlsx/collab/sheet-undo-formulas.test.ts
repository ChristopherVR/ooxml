import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { childMap, sharedWorkbook } from './schema';
import { sheetEntries } from './sheets';
import { SheetFormulas } from './sheet-formulas';
import { writeSettledCell } from './cached-cell';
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

it.each([
	['One', 0],
	['One', 3],
	['New tab', 0],
	['New tab', 3],
] as const)(
	'keeps old and new references separate when reusing %s on client %i',
	async (name, id) => {
		const a = peer(createWorkbook({ sheets: [name, 'Two', 'Base'] }), undefined, 2);
		const b = peer(createWorkbook(), a, 1);
		const direct = "'" + name + "'!A1";
		b.edit.setCellInput(0, 0, 0, '123');
		b.edit.setCellInput(2, 0, 0, '7');
		b.edit.setCellInput(1, 0, 0, '=' + direct);
		b.edit.setCellInput(1, 1, 0, '=SUM(' + direct + ':A2)+5+Base!A1');
		sync(a, b);
		a.edit.renameSheet(0, 'Original');
		b.edit.deleteSheet(0);
		sync(a, b);
		const c = peer(createWorkbook(), a, id);
		c.edit.addSheet(name);
		c.edit.setCellInput(2, 0, 0, '999');
		c.edit.setCellInput(0, 2, 0, '=' + direct);
		c.edit.setDefinedName({ name: 'Replacement', formula: direct });
		c.edit.setCellInput(0, 3, 0, '=Replacement');
		c.edit.setCellInput(0, 4, 0, '=SUM(' + direct + ':A2)+5+Base!A1');
		c.edit.setCellInput(0, 5, 0, '=' + direct + '&"' + name + '!A1"&Base!A1');
		sync(a, b, c);
		const verify = (book: Workbook, restored: boolean) => {
			const two = book.sheets.find((s) => s.name === 'Two')!;
			const values = Array.from({ length: 6 }, (_, i) => getCell(two, i, 0)?.value);
			const ref = { error: '#REF!' };
			expect(values).toEqual([
				restored ? 123 : ref,
				restored ? 135 : ref,
				999,
				999,
				1011,
				'999' + name + '!A17',
			]);
		};
		for (const replay of [b.room.undo, b.room.redo, b.room.undo]) {
			expect(replay()).toBe(true);
			sync(a, b, c);
			const restored = replay === b.room.undo;
			const fresh = peer(createWorkbook(), a, 4);
			for (const p of [a, b, c, fresh]) {
				verify(p.edit.workbook, restored);
				verify(await loadXlsx(await saveXlsx(p.edit.workbook)), restored);
			}
			fresh.room.dispose();
			fresh.doc.destroy();
		}
	},
);
it('keeps the shared reference through deferred calculation and ignores ambiguous tags', () => {
	const a = peer(createWorkbook({ sheets: ['One', 'Two'] }), undefined, 1);
	a.edit.setCellInput(1, 0, 0, '=One!A1+One!A1');
	a.edit.setCellInput(1, 1, 0, '=A1');
	const shared = sharedWorkbook(a.doc);
	const entries = sheetEntries(shared.sheets);
	const cells = childMap(entries[1]!.map, 'cells')!;
	expect(cells.get('A2')).not.toHaveProperty('tabs');
	expect(cells.get('A1')).toMatchObject({ tabs: [['one', entries[0]!.key]] });
	writeSettledCell(cells, 'A1', { f: 'One!A1+One!A1', t: 'n', v: 8 }, new SheetFormulas(entries));
	expect(getCell(readSharedWorkbook(a.doc).sheets[1]!, 0, 0)?.value).toBe(8);
	for (const tabs of [
		[
			['one', entries[1]!.key],
			['one', 'unknown'],
		],
		[['one', 'x'.repeat(129)]],
	]) {
		cells.set('A1', { f: 'One!A1+One!A1', tabs });
		expect(getCell(readSharedWorkbook(a.doc).sheets[1]!, 0, 0)?.formula).toBe('One!A1+One!A1');
	}
});
