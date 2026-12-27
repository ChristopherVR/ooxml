import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { getCell } from '../cells';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { PartIds } from './keyed';
import { sharedWorkbook } from './schema';
import { holdTables, separateTables } from './table-ids';
import { type Peer, peer, sync } from './test-support/peers';

const range = (ref: string) => parseRange(ref)!;

function addTable(edit: EditSession, sheet: number): string {
	['Kind', 'Sum', 'Fruit', '3'].forEach((text, n) =>
		edit.setCellInput(sheet, Math.floor(n / 2), n % 2, text),
	);
	return edit.createTable(sheet, range('A1:B2'), true).name;
}
const addSlicer = (edit: EditSession, sheet: number, table: string): string =>
	edit.insertSlicer(sheet, { kind: 'table', table, column: 'Kind' });

const tablesOf = ({ sheets }: Workbook) =>
	sheets.map((sheet) => sheet.tables.map(({ id, name, displayName }) => [id, name, displayName]));
/** The table each slicer filters, by the sheet that draws it. */
const filtered = ({ sheets, slicers }: Workbook) =>
	sheets.map(({ drawings }) =>
		drawings.flatMap((frame) => {
			if (frame.kind !== 'slicer') return [];
			const view = slicers!.slicers.find(({ name }) => name === frame.name)!;
			const { source } = slicers!.caches.find(({ name }) => name === view.cache)!;
			return source.kind === 'table' ? [source.tableId] : [];
		}),
	);

describe('tables that two people add at the same moment', () => {
	it('get an id and a name of their own, and keep their slicers', async () => {
		const bytes = await saveXlsx(createWorkbook({ sheets: ['One', 'Two'] }));
		const a = peer(await loadXlsx(bytes), undefined, 1);
		const b = peer(await loadXlsx(bytes), a, 2);
		addSlicer(b.edit, 1, addTable(b.edit, 1));
		addSlicer(a.edit, 0, addTable(a.edit, 0));
		sync(a, b);
		for (const { edit, errors } of [a, b]) {
			expect(tablesOf(edit.workbook)).toEqual([
				[[1, 'Table1', 'Table1']],
				[[2, 'Table2', 'Table2']],
			]);
			expect(filtered(edit.workbook)).toEqual([[1], [2]]);
			expect(errors).toEqual([]);
		}
		// Another change of the later table, by whoever still has the old id, moves nothing on.
		b.edit.updateTable(1, 'Table2', { showColumnStripes: true });
		sync(a, b);
		expect(tablesOf(a.edit.workbook)).toEqual(tablesOf(b.edit.workbook));
		expect(filtered(a.edit.workbook)).toEqual([[1], [2]]);
		const saved = await loadXlsx(await saveXlsx(a.edit.workbook));
		expect(tablesOf(saved)).toEqual([[[1, 'Table1', 'Table1']], [[2, 'Table2', 'Table2']]]);
	});

	it('keep a slicer of a room that shares none on its own table', () => {
		const workbook = createWorkbook({ sheets: ['One', 'Two'] });
		const edit = createEditSession(workbook);
		addSlicer(edit, 1, addTable(edit, 1));
		const { doc, room: old } = peer(structuredClone(workbook), undefined, 9);
		// Someone of this build would share the slicers again.
		old.dispose();
		const shared = sharedWorkbook(doc);
		shared.meta.delete('slicers');
		shared.parts.slicers.clear();
		const a = peer(workbook, { doc } as Peer, 1);
		const room = sharedWorkbook(a.doc);
		const [first] = [...room.sheets.keys()];
		const [entry] = [...room.parts.tables.values()];
		a.doc.transact(() => room.parts.tables.set(`${first}/other`, entry), 'other program');
		expect(tablesOf(workbook)).toEqual([[[1, 'Table1', 'Table1']], [[2, 'Table2', 'Table2']]]);
		expect(filtered(workbook)).toEqual([[], [2]]);
		expect(workbook.slicers!.dirty).toBe(true);
	});

	it('take their sheet views along, and the first free number', () => {
		const workbook = createWorkbook({ sheets: ['One', 'Two', 'Three'] });
		const edit = createEditSession(workbook);
		for (const sheet of [0, 1, 2]) addTable(edit, sheet);
		const [one, two, three] = workbook.sheets.map((sheet) => sheet.tables[0]!);
		Object.assign(one!, { id: 7, name: 'A1x', displayName: 'A1x' });
		Object.assign(two!, { id: 7, name: 'a1X', displayName: 'a1X' });
		Object.assign(three!, { id: Number.NaN, name: 'Table1', displayName: 'Table1' });
		workbook.definedNames.push({ name: 'a1x1', formula: '1' });
		const filter = { id: '{1}', tableId: 7, columns: [] };
		for (const sheet of workbook.sheets)
			sheet.namedSheetViews = [{ id: '{2}', name: 'Mine', filters: [{ ...filter }] }];
		const none = new PartIds();
		const follow = holdTables(workbook, () => none);
		expect([...separateTables(workbook)].sort()).toEqual([1, 2]);
		follow();
		expect(tablesOf(workbook)).toEqual([
			[[7, 'A1x', 'A1x']],
			[[1, 'a1X2', 'a1X2']],
			[[2, 'Table1', 'Table1']],
		]);
		const ids = workbook.sheets.map((sheet) => sheet.namedSheetViews![0]!.filters![0]!.tableId);
		expect(ids).toEqual([7, 1, 7]);
		expect([...separateTables(workbook)]).toEqual([]);
	});

	/** Each of two people adds a table of its own at once; the first one's client id is `first`. */
	async function clash(first: number, second: number) {
		const bytes = await saveXlsx(createWorkbook({ sheets: ['One', 'Two', 'Three'] }));
		const a = peer(await loadXlsx(bytes), undefined, first);
		const b = peer(await loadXlsx(bytes), a, second);
		addTable(a.edit, 0);
		addTable(b.edit, 1);
		b.edit.setCellInput(1, 1, 1, '5');
		return { a, b };
	}
	const names = (p: Peer) =>
		p.edit.workbook.sheets.flatMap((sheet) => sheet.tables.map((table) => table.displayName));
	const total = (p: Peer) => getCell(p.edit.workbook.sheets[2]!, 0, 0)?.value;

	/** All see the same tables, and somebody who opens the room now does too. */
	function agree(...peers: Peer[]): string[] {
		const all = [...peers, peer(createWorkbook(), peers[0], 7)];
		for (const p of all) {
			expect(tablesOf(p.edit.workbook)).toEqual(tablesOf(all[0]!.edit.workbook));
			expect(total(p)).toEqual(total(all[0]!));
			expect(p.errors).toEqual([]);
		}
		all.at(-1)!.room.dispose();
		return names(all[0]!);
	}

	const ORDERS = [
		[1, 2],
		[2, 1],
	] as const;

	it.each(ORDERS)('have the same names for everybody after an undo (%i, %i)', async (...ids) => {
		const { a, b } = await clash(...ids);
		sync(a, b);
		expect(agree(a, b).sort()).toEqual(['Table1', 'Table2']);
		// A formula of a third person that names one of them; both tables have other sums.
		const c = peer(createWorkbook(), a, 5);
		c.edit.setCellInput(2, 0, 0, '=SUM(Table1[Sum])');
		sync(a, b, c);
		agree(a, b, c);
		// The values of the table that is taken back: its cells are steps of their own.
		while (a.room.canUndo()) a.room.undo();
		sync(a, b, c);
		expect(names(a)).toHaveLength(1);
		agree(a, b, c);
		while (a.room.canRedo()) a.room.redo();
		sync(a, b, c);
		expect(agree(a, b, c).sort()).toEqual(['Table1', 'Table2']);
	});

	it.each(ORDERS)('have them whoever hears of the other last (%i, %i)', async (...ids) => {
		const { a, b } = await clash(...ids);
		// The third person sees one table first, uses it, and the other arrives later.
		const c = peer(createWorkbook(), b, 5);
		c.edit.setCellInput(2, 0, 0, '=SUM(Table1[Sum])');
		sync(b, c);
		expect(total(c)).toBe(5);
		sync(a, c);
		sync(a, b, c);
		expect(agree(a, b, c).sort()).toEqual(['Table1', 'Table2']);
	});

	it.each(ORDERS)(
		'keep the names people see when the first is renamed or deleted (%i, %i)',
		async (...ids) => {
			const { a, b } = await clash(...ids);
			sync(a, b);
			const at = a.edit.workbook.sheets.findIndex(({ tables }) => tables[0]?.name === 'Table1');
			const other = 1 - at;
			b.edit.updateTable(at, 0, { name: 'Stock', displayName: 'Stock' });
			sync(a, b);
			expect(agree(a, b).sort()).toEqual(['Stock', 'Table2']);
			b.edit.convertTableToRange(at, 0);
			sync(a, b);
			expect(agree(a, b)).toEqual(['Table2']);
			expect(a.edit.workbook.sheets[other]!.tables[0]!.name).toBe('Table2');
		},
	);

	it.each(ORDERS)('lose no edit to the name another one had first (%i, %i)', async (...ids) => {
		const { a, b } = await clash(...ids);
		sync(a, b);
		const kept = b.edit.workbook.sheets[1]!.tables[0]!.name;
		// One table goes while the other one is made longer.
		a.edit.convertTableToRange(0, 0);
		b.edit.setCellInput(1, 2, 1, '6');
		b.edit.resizeTable(1, 0, range('A1:B3'));
		b.edit.setCellInput(2, 0, 0, `=SUM(${kept}[Sum])`);
		sync(a, b);
		const longer = (p: Peer) => {
			const [table] = p.edit.workbook.sheets[1]!.tables;
			expect([table!.name, table!.range]).toEqual([kept, range('A1:B3')]);
			expect(total(p)).toBe(11);
		};
		expect(agree(a, b)).toEqual([kept]);
		for (const p of [a, b]) longer(p);
		a.room.undo();
		sync(a, b);
		expect(agree(a, b).sort()).toEqual(['Table1', 'Table2']);
		for (const p of [a, b]) longer(p);
	});

	it.each(ORDERS)('keep the names formulas use when one is taken back (%i, %i)', async (...ids) => {
		const { a, b } = await clash(...ids);
		sync(a, b);
		for (const [mine, other, at] of [
			[a, b, 1],
			[b, a, 0],
		] as const) {
			const { name } = other.edit.workbook.sheets[at]!.tables[0]!;
			other.edit.setCellInput(2, 0, 0, `=SUM(${name}[Sum])`);
			sync(a, b);
			while (mine.room.canUndo()) mine.room.undo();
			sync(a, b);
			expect(agree(a, b)).toEqual([name]);
			expect(total(a)).toBe(at ? 5 : 3);
			while (mine.room.canRedo()) mine.room.redo();
			sync(a, b);
			expect(agree(a, b).sort()).toEqual(['Table1', 'Table2']);
		}
	});

	it.each(ORDERS)('can be given the name they were added with (%i, %i)', async (...ids) => {
		const { a, b } = await clash(...ids);
		sync(a, b);
		const at = a.edit.workbook.sheets.findIndex(({ tables }) => tables[0]?.name === 'Table2');
		a.edit.convertTableToRange(1 - at, 0);
		sync(a, b);
		const rename = (p: Peer, name: string) => {
			p.edit.updateTable(at, 0, { name, displayName: name });
			sync(a, b);
			expect(agree(a, b)).toEqual([name]);
		};
		rename(b, 'Table1');
		b.room.undo();
		sync(a, b);
		expect(agree(a, b)).toEqual(['Table2']);
		rename(a, 'Stock');
		rename(b, 'Table1');
	});

	it('keep the name formulas use when only the other name is taken', () => {
		const workbook = createWorkbook({ sheets: ['One', 'Two'] });
		const edit = createEditSession(workbook);
		for (const sheet of [0, 1]) addTable(edit, sheet);
		const [one, two] = workbook.sheets.map((sheet) => sheet.tables[0]!);
		Object.assign(one!, { name: 'Raw', displayName: 'Sales' });
		Object.assign(two!, { name: 'raw', displayName: 'Stock' });
		expect([...separateTables(workbook)]).toEqual([1]);
		expect(tablesOf(workbook)).toEqual([[[1, 'Raw', 'Sales']], [[2, 'Stock1', 'Stock']]]);
	});

	it('take no name from a note that is none', () => {
		const a = peer(createWorkbook({ sheets: ['One'] }), undefined, 1);
		addTable(a.edit, 0);
		const { meta, parts } = sharedWorkbook(a.doc);
		const note = `tables:${[...parts.tables.keys()][0]}`;
		for (const bad of [
			'x',
			{ name: 'x', displayName: ['Table1'], id: ['1', 9] },
			{ id: [1, 0.5], displayName: ['Table1', ''] },
			{ id: [1, 2 ** 40], displayName: ['Table1', 'x'.repeat(256)] },
			{ displayName: ['Table1', { a: 1 }], source: ['Table1', 'x'] },
			{ displayName: ['Table7', 'x'] },
		]) {
			a.doc.transact(() => meta.set(note, bad), 'other program');
			expect(tablesOf(a.edit.workbook)).toEqual([[[1, 'Table1', 'Table1']]]);
		}
		a.doc.transact(() => meta.set(note, { displayName: ['Table1', 'Shown'] }), 'other program');
		expect(tablesOf(a.edit.workbook)).toEqual([[[1, 'Table1', 'Shown']]]);
		expect(a.errors).toEqual([]);
	});

	it.each(ORDERS)('keep the PivotTable made of each on its own table (%i, %i)', async (...ids) => {
		const bytes = await saveXlsx(createWorkbook({ sheets: ['One', 'Two', 'Three'] }));
		const a = peer(await loadXlsx(bytes), undefined, ids[0]);
		const b = peer(await loadXlsx(bytes), a, ids[1]);
		const add = (edit: EditSession, sheet: number, texts: readonly string[]): void => {
			texts.forEach((text, n) => edit.setCellInput(sheet, Math.floor(n / 2), n % 2, text));
			const table = edit.createTable(sheet, range('A1:B2'), true).name;
			edit.createPivotTable(
				sheet,
				{ row: 0, col: 4 },
				{ source: table, rowField: texts[0]!, valueField: texts[1]! },
			);
		};
		add(a.edit, 0, ['Kind', 'Sum', 'Fruit', '3']);
		add(b.edit, 1, ['Town', 'People', 'Rome', '5']);
		sync(a, b);
		agree(a, b);
		for (const p of [a, b]) {
			for (const sheet of p.edit.workbook.sheets.slice(0, 2))
				expect(sheet.pivotTables!.map(({ source }) => source)).toEqual([sheet.tables[0]!.name]);
			const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
			for (const sheet of saved.sheets.slice(0, 2))
				expect(sheet.pivotTables!.map(({ source }) => source)).toEqual([sheet.tables[0]!.name]);
		}
		// A refresh reads the table the report was made of.
		b.edit.setCellInput(1, 1, 1, '6');
		b.edit.refreshPivotTable(1, b.edit.workbook.sheets[1]!.pivotTables![0]!.name);
		sync(a, b);
		expect(a.edit.workbook.sheets[1]!.pivotTables![0]!.records).toEqual([['Rome', 6]]);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});
});

it('saves a copied sheet with a table for whoever does not have its file', async () => {
	const workbook = createWorkbook();
	addTable(createEditSession(workbook), 0);
	const a = peer(await loadXlsx(await saveXlsx(workbook)), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	a.edit.duplicateSheet(0);
	sync(a, b);
	// The part a table was copied from is one of the file of whoever copied it.
	expect(JSON.stringify([...a.doc.getMap('xlsx:tables').values()])).not.toContain('xl/tables');
	for (const p of [a, b]) {
		const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
		expect(saved.sheets.map(({ tables }) => tables.map(({ name }) => name))).toEqual([
			['Table1'],
			['Table1_2'],
		]);
	}
});
