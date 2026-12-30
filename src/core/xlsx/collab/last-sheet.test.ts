import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { isSharedWorkbookEmpty, readSharedWorkbook, writeSharedWorkbook } from './adapter';
import { sharedWorkbook } from './schema';
import { peer, sync, type Peer } from './test-support/peers';

const contents = (book: Workbook) =>
	book.sheets.map((sheet) => [sheet.name, sheet.sheetId, sheet.state, getCell(sheet, 0, 0)?.value]);

function pair(sheets = ['One', 'Two'], hidden = false) {
	const book = createWorkbook({ sheets });
	if (hidden) book.sheets.at(-1)!.state = 'veryHidden';
	const a = peer(book, undefined, 1);
	sheets.forEach((name, i) => a.edit.setCellInput(i, 0, 0, name + ' data'));
	const b = peer(createWorkbook(), a, 2);
	sync(a, b);
	return { a, b, keys: sheets.map((_, i) => a.room.sheetKey(i)) };
}

async function agrees(peers: Peer[], expected: ReturnType<typeof contents>) {
	for (const p of peers) {
		expect(contents(p.edit.workbook)).toEqual(expected);
		expect(contents(readSharedWorkbook(p.doc))).toEqual(expected);
		expect(contents(await loadXlsx(await saveXlsx(p.edit.workbook)))).toEqual(expected);
		expect(p.errors).toEqual([]);
		expect(p.leftOut).toEqual([]);
	}
}

const one = ['One', 1, 'visible', 'One data'];
const two = ['Two', 2, 'visible', 'Two data'];

it.each([false, true])(
	'resolves opposite deletions before a late join and reconnect (reverse %s)',
	async (reverse) => {
		const { a, b, keys } = pair();
		a.edit.deleteSheet(0);
		b.edit.deleteSheet(1);
		b.edit.setCellInput(0, 1, 0, 'after deletion');
		const peers = reverse ? [b, a] : [a, b];
		sync(...peers);
		sync(...peers);
		await agrees(peers, [one]);
		const c = peer(createWorkbook({ sheets: ['Joining'] }), a, 3);
		sync(...peers, c);
		await agrees([a, b, c], [one]);
		for (const p of [a, b, c]) {
			expect(p.room.sheetKey(0)).toBe(keys[0]);
			expect(getCell(p.edit.workbook.sheets[0]!, 1, 0)?.value).toBe('after deletion');
		}
		a.room.dispose();
		b.room.dispose();
		const d = peer(createWorkbook(), c, 4);
		await agrees([c, d], [one]);
	},
);

it('can undo and redo the winning deletion without emptying the room again', async () => {
	const { a, b, keys } = pair();
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	sync(a, b);
	sync(a, b);
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	await agrees([a, b], [one, two]);
	expect(a.room.sheetKey(1)).toBe(keys[1]);
	expect(b.room.redo()).toBe(true);
	sync(a, b);
	await agrees([a, b], [one]);
});

it('does not duplicate the restored sheet when the other editor undoes the conflicting deletion', async () => {
	const { a, b, keys } = pair();
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	sync(a, b);
	sync(a, b);
	a.room.undo();
	sync(a, b);
	await agrees([a, b], [one]);
	expect(a.room.sheetKey(0)).toBe(keys[0]);
	a.room.redo();
	sync(a, b);
	sync(a, b);
	await agrees([a, b], [one]);
});

it('does not resurrect extra worksheets when a third editor receives both deletions at once', async () => {
	const { a, b } = pair();
	const c = peer(createWorkbook(), a, 3);
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	b.edit.setCellInput(0, 1, 0, 'after deletion');
	const updates = [a, b].map((p) => Y.encodeStateAsUpdate(p.doc, Y.encodeStateVector(c.doc)));
	Y.applyUpdate(c.doc, Y.mergeUpdates(updates));
	sync(a, b, c);
	await agrees([a, b, c], [one]);
	expect(getCell(c.edit.workbook.sheets[0]!, 1, 0)?.value).toBe('after deletion');
});

it('does not let a relay with an older copy publish the elected sheet', async () => {
	const { a, b } = pair();
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	const relay = peer(createWorkbook(), b, 3);
	b.edit.setCellInput(0, 0, 0, 'updated');
	Y.applyUpdate(relay.doc, Y.encodeStateAsUpdate(a.doc));
	await expect(saveXlsx(relay.edit.workbook)).rejects.toThrow(/visible sheet/i);
	sync(a, relay, b);
	await agrees([a, b, relay], [['One', 1, 'visible', 'updated']]);
});

it('recovers an opposing deletion that an older writer sent without a sheet choice', async () => {
	const { a, b, keys } = pair();
	a.edit.deleteSheet(0);
	sharedWorkbook(b.doc).sheets.delete(keys[1]!);
	sync(a, b);
	sync(a, b);
	await agrees([a, b], [two]);
	expect(b.room.sheetKey(0)).toBe(keys[1]);
});

it('cannot undo with stale contents while waiting for the writer with the latest edits', async () => {
	const { a, b } = pair();
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	b.edit.setCellInput(0, 1, 0, 'last edit');
	Y.applyUpdate(a.doc, Y.encodeStateAsUpdate(b.doc));
	await expect(saveXlsx(a.edit.workbook)).rejects.toThrow(/visible sheet/i);
	expect(a.room.canUndo()).toBe(false);
	expect(a.room.undo()).toBe(false);
	expect(a.room.redo()).toBe(false);
	sync(a, b);
	sync(a, b);
	await agrees([a, b], [one]);
	for (const p of [a, b])
		expect(getCell(p.edit.workbook.sheets[0]!, 1, 0)?.value).toBe('last edit');
});

it.each([true, false])(
	'keeps new and replaced cells undoable after sheet recovery (delayed writer %s)',
	async (delayed) => {
		const { a, b } = pair();
		a.edit.deleteSheet(0);
		b.edit.deleteSheet(1);
		b.edit.setCellInput(0, 0, 0, 'changed');
		b.edit.setCellInput(0, 1, 0, 'new');
		if (delayed) b.gate(false);
		sync(a, b);
		if (delayed) b.gate(true);
		const check = (first: string, second?: string) => {
			sync(a, b);
			for (const p of [a, b]) {
				const sheet = p.edit.workbook.sheets[0]!;
				expect(getCell(sheet, 0, 0)?.value).toBe(first);
				expect(getCell(sheet, 1, 0)?.value ?? undefined).toBe(second);
			}
		};
		check('changed', 'new');
		expect(b.room.undo()).toBe(true);
		check('changed');
		expect(b.room.undo()).toBe(true);
		check('One data');
		expect(b.room.redo()).toBe(true);
		check('changed');
		expect(b.room.redo()).toBe(true);
		check('changed', 'new');
		await agrees([a, b], [['One', 1, 'visible', 'changed']]);
	},
);

it('never exposes a very hidden tab when three editors delete all three visible sheets at once', async () => {
	const { a, b } = pair(['One', 'Two', 'Three', 'Private']);
	a.edit.setSheetState(3, 'veryHidden');
	sync(a, b);
	const c = peer(createWorkbook(), a, 3);
	const peers = [a, b, c];
	peers.forEach((p, index) => p.edit.deleteSheet(index));
	const merged = Y.mergeUpdates(peers.map((p) => Y.encodeStateAsUpdate(p.doc)));
	for (const p of peers) Y.applyUpdate(p.doc, merged);
	sync(...peers);
	await agrees(peers, [one, ['Private', 4, 'veryHidden', 'Private data']]);
});

it.each(['012', '021', '102', '120', '201', '210'])(
	'recovers the last visible sheet when three deletions arrive separately in order %s',
	async (order) => {
		const { a, b, keys } = pair(['One', 'Two', 'Three', 'Private'], true);
		const c = peer(createWorkbook(), a, 3);
		const peers = [a, b, c];
		peers.forEach((p, i) => p.edit.deleteSheet(i));
		c.edit.setCellInput(0, 1, 0, 'first');
		c.edit.setCellInput(1, 1, 0, 'second');
		const updates = peers.map((p) => Y.encodeStateAsUpdate(p.doc));
		for (const id of order) {
			const i = Number(id);
			for (const p of peers) if (p !== peers[i]) Y.applyUpdate(p.doc, updates[i]!);
		}
		sync(...peers);
		// The elected writer deleted Three. It retains the last tab visible to it.
		const kept = order.indexOf('0') < order.indexOf('1') ? 1 : 0;
		await agrees(peers, [kept ? two : one, ['Private', 4, 'veryHidden', 'Private data']]);
		for (const p of peers) {
			expect(p.room.sheetKey(0)).toBe(keys[kept]);
			expect(getCell(p.edit.workbook.sheets[0]!, 1, 0)?.value).toBe(kept ? 'second' : 'first');
		}
	},
);

it('restores visibility when a deletion collides with hiding the last remaining sheet', async () => {
	const { a, b } = pair();
	a.edit.setSheetState(0, 'hidden');
	b.edit.deleteSheet(1);
	sync(a, b);
	sync(a, b);
	await agrees([a, b], [one]);
});

it('recovers a sheet name, formula and note without overwriting edits on another tab', async () => {
	const { a, b } = pair(['One', 'Two', 'Private'], true);
	const name = { name: 'Rate', formula: '5', localSheet: 0 };
	b.edit.setDefinedName(name);
	b.edit.setCellInput(0, 1, 0, '=Rate+1');
	b.edit.setComment(0, { row: 0, col: 0 }, 'Keep me', 'Ada');
	sync(a, b);
	a.edit.deleteSheet(0);
	a.edit.renameSheet(1, 'Renamed');
	b.edit.deleteSheet(1);
	sync(a, b);
	sync(a, b);
	const c = peer(createWorkbook(), b, 3);
	for (const p of [a, b, c]) {
		const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
		expect(saved.definedNames).toContainEqual(expect.objectContaining(name));
		expect(saved.sheets[1]!.name).toBe('Renamed');
		expect(saved.sheets[0]!.comments[0]!.text).toBe('Keep me');
		expect(getCell(saved.sheets[0]!, 1, 0)).toMatchObject({ formula: 'Rate+1', value: 6 });
	}
});

it('retains the one visible survivor without exposing a very hidden sheet', async () => {
	const { a, b } = pair(['One', 'Two', 'Private'], true);
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	sync(a, b);
	sync(a, b);
	await agrees([a, b], [one, ['Private', 3, 'veryHidden', 'Private data']]);
});

it.each([true, false])('keeps ordinary concurrent deletions (same sheet %s)', async (same) => {
	const { a, b } = pair(same ? ['One', 'Two'] : ['One', 'Two', 'Three']);
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(same ? 0 : 1);
	sync(a, b);
	await agrees([a, b], same ? [two] : [['Three', 3, 'visible', 'Three data']]);
});

it('keeps a joiner from seeding or saving the merged room while its writer is disconnected', async () => {
	const { a, b } = pair();
	a.edit.deleteSheet(0);
	b.edit.deleteSheet(1);
	b.gate(false);
	sync(a, b);
	const c = peer(createWorkbook({ sheets: ['Joining'] }), a, 3);
	c.gate(false);
	c.gate(true);
	expect(sharedWorkbook(c.doc).sheets.size).toBe(0);
	expect(isSharedWorkbookEmpty(c.doc)).toBe(false);
	expect(() => readSharedWorkbook(c.doc)).toThrow(/visible sheet/i);
	expect(() => writeSharedWorkbook(c.doc, createWorkbook())).toThrow(/visible sheet/i);
	for (const p of [a, b, c]) {
		expect(() => p.edit.setCellInput(0, 0, 0, 'pending')).toThrow(/visible sheet/i);
		await expect(saveXlsx(p.edit.workbook)).rejects.toThrow(/visible sheet/i);
	}
	b.gate(true);
	sync(a, b, c);
	await agrees([a, b, c], [one]);
});

it('never treats a previously seeded empty room from an older writer as new', async () => {
	const seeded = new Y.Doc();
	expect(isSharedWorkbookEmpty(seeded)).toBe(true);
	writeSharedWorkbook(seeded, createWorkbook());
	sharedWorkbook(seeded).sheets.clear();
	expect(isSharedWorkbookEmpty(seeded)).toBe(false);
	expect(() => readSharedWorkbook(seeded)).toThrow(/visible sheet/i);
});
