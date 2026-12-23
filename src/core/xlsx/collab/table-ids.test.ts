import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { separateTables } from './table-ids';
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
		const { doc } = peer(structuredClone(workbook), undefined, 9);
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
		expect([...separateTables(workbook)].sort()).toEqual([1, 2]);
		expect(tablesOf(workbook)).toEqual([
			[[7, 'A1x', 'A1x']],
			[[1, 'a1X2', 'a1X2']],
			[[2, 'Table1', 'Table1']],
		]);
		const ids = workbook.sheets.map((sheet) => sheet.namedSheetViews![0]!.filters![0]!.tableId);
		expect(ids).toEqual([7, 1, 7]);
		expect([...separateTables(workbook)]).toEqual([]);
	});
});
