// Three peers changing views, tables, rows and cells at once, with undo: they always end with the
// same workbook, no remote change fails, and every copy saves and opens again.
import { describe, expect, it } from 'vitest';
import { formatRange, parseRange } from '../address';
import { defaultViewWorkbook } from '../named-views';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

/** A small seeded generator (mulberry32), so a failing seed can be run again. */
function randomOf(seed: number): (below: number) => number {
	let state = seed;
	return (below) => {
		state = (state + 0x6d2b79f5) | 0;
		let t = Math.imul(state ^ (state >>> 15), 1 | state);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * below);
	};
}

/** What the peers must agree on: the sheet as it is in Default. */
function stateOf(p: Peer) {
	const sheet = defaultViewWorkbook(p.edit.workbook).sheets[0]!;
	return {
		cells: [...sheet.rows]
			.flatMap(([row, line]) =>
				[...line].map(([col, cell]) => [row, col, cell.formula, cell.value] as const),
			)
			.filter(([, , formula, value]) => formula !== undefined || value !== null)
			.sort((a, b) => a[0] - b[0] || a[1] - b[1]),
		hidden: [...sheet.rowInfo]
			.filter(([, info]) => info.hidden)
			.map(([row]) => row)
			.sort((a, b) => a - b),
		filter: sheet.autoFilter && [formatRange(sheet.autoFilter.range), sheet.autoFilter.columns],
		tables: sheet.tables.map(({ id, name, range, columns }) => [
			id,
			name,
			formatRange(range),
			columns.map((column) => [column.name, column.filter?.values]),
		]),
		views: (sheet.namedSheetViews ?? []).map(({ id, name, filters }) => [id, name, filters]),
	};
}

const KINDS = ['keep', 'drop', 'other'];

function act(p: Peer, random: (below: number) => number): void {
	const { edit, room } = p;
	const sheet = edit.workbook.sheets[0]!;
	const views = sheet.namedSheetViews ?? [];
	const view = views[random(Math.max(1, views.length))];
	const table = sheet.tables[0];
	const row = 1 + random(5);
	const steps: (() => unknown)[] = [
		() => edit.saveNamedSheetView(0, `View ${random(6)}`),
		() => view && edit.showNamedSheetView(0, view.id),
		() => edit.showNamedSheetView(0),
		() => view && edit.deleteNamedSheetView(0, view.id),
		() => table && edit.convertTableToRange(0, table.name),
		() => !table && edit.createTable(0, parseRange('A1:B5')!, true),
		() => edit.setAutoFilter(0, random(3) ? parseRange('D1:E5') : undefined),
		() => edit.setFilterCriteria(0, 3, random(3) ? { values: [KINDS[random(3)]!] } : undefined),
		() => table && edit.setFilterCriteria(0, 0, { values: [KINDS[random(3)]!] }, table.name),
		() => edit.sort(0, parseRange('D1:E5')!, [{ col: 4, descending: !random(2) }], true),
		() => edit.setCellValue(0, row, 4, random(100)),
		() => edit.setCellValue(0, row, 0, KINDS[random(3)]!),
		() => edit.insertRows(0, 1 + random(6), 1),
		() => edit.deleteRows(0, 2 + random(4), 1),
		() => room.undo(),
		() => room.undo(),
		() => room.redo(),
	];
	try {
		steps[random(steps.length)]!();
	} catch (error) {
		// A command refused in the state a view or table left is an answer, not a failure.
		if (!(error instanceof Error) || error instanceof TypeError) throw error;
	}
}

describe('sheet views under concurrent editing', () => {
	it.each(Array.from({ length: 40 }, (_, i) => i + 1))(
		'converges and saves (seed %i)',
		async (seed) => {
			const random = randomOf(seed);
			const a = peer(createWorkbook({ sheets: ['Sheet1'] }), undefined, 1);
			const grid = Array.from({ length: 5 }, (_, r) => [
				r ? KINDS[r % 3]! : 'Kind',
				r ? r * 10 : 'Amount',
				null,
				r ? KINDS[(r + 1) % 3]! : 'Kind',
				r ? 50 - r : 'Amount',
			]);
			a.edit.setRangeValues(0, { row: 0, col: 0 }, grid);
			a.edit.createTable(0, parseRange('A1:B5')!, true);
			a.edit.setAutoFilter(0, parseRange('D1:E5')!);
			a.edit.setCellInput(0, 0, 8, '=SUBTOTAL(9,E1:E20)');
			const peers = [a, peer(createWorkbook(), a, 2), peer(createWorkbook(), a, 3)];
			for (let round = 0; round < 12; round++) {
				for (const p of peers) for (let n = random(4); n > 0; n--) act(p, random);
				const left = random(4);
				sync(...peers.filter((_, i) => i !== left));
			}
			sync(...peers);
			for (const p of peers) p.edit.showNamedSheetView(0);
			sync(...peers);
			const [first, ...others] = peers.map(stateOf);
			for (const other of others) expect(other).toEqual(first);
			for (const p of peers) {
				expect(p.errors).toEqual([]);
				expect(p.leftOut).toEqual([]);
				const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
				expect((saved.sheets[0]?.namedSheetViews ?? []).map((view) => view.name)).toEqual(
					first!.views.map(([, name]) => name),
				);
			}
		},
	);
});
