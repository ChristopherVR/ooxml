import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { childMap, sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

function book() {
	const workbook = createWorkbook({ sheets: ['One', 'Two'] });
	const edit = createEditSession(workbook);
	edit.setCellInput(0, 0, 0, 'One data');
	edit.setCellInput(1, 0, 0, 'Two data');
	return workbook;
}

function contents(workbook: Workbook) {
	return workbook.sheets.map((sheet) => [
		sheet.name,
		sheet.sheetId,
		sheet.state,
		getCell(sheet, 0, 0)?.value,
	]);
}

const original = contents(book());

function check(peers: Peer[], expected = original) {
	for (const p of peers) {
		expect(contents(p.edit.workbook)).toEqual(expected);
		expect(contents(readSharedWorkbook(p.doc))).toEqual(expected);
		expect(p.errors).toEqual([]);
		expect(p.leftOut).toEqual([]);
	}
}

describe.each([
	[1, 2],
	[2, 1],
])('Undo of Delete Sheet against a rename (%i, %i)', (first, second) => {
	it.each([
		[0, false],
		[0, true],
		[1, false],
		[1, true],
	] as const)('restores tab %i through repeated Undo and Redo (reverse %s)', (index, reverse) => {
		const a = peer(book(), undefined, first);
		const b = peer(createWorkbook(), a, second);
		const peers = reverse ? [b, a] : [a, b];
		const key = a.room.sheetKey(index);
		const remaining = original.filter((_, i) => i !== index);
		a.edit.renameSheet(index, 'New');
		b.edit.deleteSheet(index);
		sync(...peers);
		check(peers, remaining);
		for (let i = 0; i < 2; i++) {
			expect(b.room.undo()).toBe(true);
			sync(...peers);
			check(peers);
			for (const p of peers) expect(p.room.sheetKey(index)).toBe(key);
			expect(b.room.redo()).toBe(true);
			sync(...peers);
			check(peers, remaining);
		}
	});
});

it('saves both tabs for existing editors and late joiners with or without the original file', async () => {
	const bytes = await saveXlsx(book());
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	a.edit.deleteSheet(0);
	b.edit.renameSheet(0, 'First');
	b.edit.renameSheet(0, 'Last');
	sync(a, b);
	expect(a.room.undo()).toBe(true);
	sync(a, b);
	const c = peer(createWorkbook(), a, 3);
	const d = peer(await loadXlsx(bytes), a, 4);
	const peers = [a, b, c, d];
	sync(...peers);
	check(peers);
	for (const p of peers)
		expect(contents(await loadXlsx(await saveXlsx(p.edit.workbook)))).toEqual(original);
});

it.each([false, true])(
	'keeps an independent rename by a third editor (late delivery %s)',
	(late) => {
		const a = peer(book(), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		const c = peer(createWorkbook(), a, 3);
		a.edit.renameSheet(0, 'New');
		b.edit.deleteSheet(0);
		c.edit.renameSheet(1, 'Kept');
		if (late) sync(a, b);
		else sync(c, b, a);
		expect(b.room.undo()).toBe(true);
		sync(a, b, c);
		const reader = peer(createWorkbook(), c, 4);
		const kept = ['Kept', 2, 'visible', 'Two data'];
		check([a, b, c, reader], [original[0]!, kept]);
		expect(b.room.redo()).toBe(true);
		sync(reader, c, b, a);
		check([a, b, c, reader], [kept]);
	},
);

it('resolves a reused name and numeric id by key and keeps both sheets', () => {
	const a = peer(book(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const key = a.room.sheetKey(1);
	a.edit.renameSheet(1, 'New');
	b.edit.deleteSheet(1);
	sync(a, b);
	a.edit.addSheet('Two');
	a.edit.setCellInput(1, 0, 0, 'New tab');
	sync(a, b);
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	check([a, b], [...original, ['Two (2)', 3, 'visible', 'New tab']]);
	expect(b.room.sheetKey(1)).toBe(key);
});

it('does not invent a name for an incomplete sheet received from another writer', () => {
	const a = peer(book(), undefined, 1);
	const key = a.room.sheetKey(0)!;
	const map = childMap(sharedWorkbook(a.doc).sheets, key)!;
	a.edit.setCellInput(1, 0, 0, 'Temporary');
	childMap(map, 'props')!.delete('name');
	expect(a.room.undo()).toBe(true);
	expect(childMap(map, 'props')!.has('name')).toBe(false);
	expect(a.leftOut).toContain('sheets.entry');
	expect(readSharedWorkbook(a.doc).warnings.length).toBeGreaterThan(0);
});

it('keeps a rename from before the race in the local Undo and Redo history', () => {
	const a = peer(book(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	b.edit.renameSheet(0, 'Before');
	sync(a, b);
	a.edit.renameSheet(0, 'Concurrent');
	b.edit.deleteSheet(0);
	sync(a, b);
	const renamed = [['Before', 1, 'visible', 'One data'], original[1]!];
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	check([a, b], renamed);
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	check([a, b]);
	expect(b.room.redo()).toBe(true);
	sync(a, b);
	check([a, b], renamed);
	expect(b.room.redo()).toBe(true);
	sync(a, b);
	check([a, b], [original[1]!]);
});

it('refuses a malformed name even if the local deletion captured it', () => {
	const a = peer(book(), undefined, 1);
	const key = a.room.sheetKey(0)!;
	const sheets = sharedWorkbook(a.doc).sheets;
	childMap(childMap(sheets, key)!, 'props')!.set('name', 'Not/Allowed');
	const b = peer(createWorkbook(), a, 2);
	b.edit.renameSheet(0, 'New');
	a.edit.deleteSheet(0);
	sync(a, b);
	expect(a.room.undo()).toBe(true);
	expect(childMap(childMap(sheets, key)!, 'props')!.has('name')).toBe(false);
	expect(a.leftOut).toContain('sheets.entry');
});
