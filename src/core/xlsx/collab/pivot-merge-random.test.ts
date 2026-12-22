// Random edits by three people who hear of each other in random order. A value somebody typed may
// only go when a person's own edit took it: never by what the binding does after a merge.
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { formatAddress, parseAddress, rangeContains } from '../address';
import { forEachCell, getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { PivotTable, PivotTablePatch, Workbook } from '../model';
import { pivotOutputMixed } from '../pivot/output-marks';
import { pivotOutputMatches } from '../pivot/output-match';
import { createWorkbook } from '../workbook';
import { XLSX_SYNC_ORIGIN } from './bind';
import { type Peer, peer, sync } from './test-support/peers';

const NAME = 'Report';
const RUNS = Number(process.env['PIVOT_MERGE_RUNS'] ?? 60);

function random(seed: number): (below: number) => number {
	let state = seed * 2654435761 + 1;
	return (below) => {
		state = (state + 0x6d2b79f5) | 0;
		let t = Math.imul(state ^ (state >>> 15), 1 | state);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) % below;
	};
}

function book(): Workbook {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	[
		['Category', 'Region', 'Amount'],
		['Fruit', 'East', '10'],
		['Fruit', 'West', '20'],
		['Veg', 'East', '5'],
		['Nuts', 'North', '40'],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	edit.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount', name: NAME },
	);
	return workbook;
}

const PATCHES: PivotTablePatch[] = [
	{ columnField: 'Region' },
	{ columnField: '' },
	{ itemFilters: [{ field: 'Category', hidden: ['Veg'] }] },
	{ itemFilters: [{ field: 'Category', hidden: ['Nuts', 'Fruit'] }] },
	{ itemFilters: [] },
	{ layout: 'tabular' },
	{ layout: 'compact' },
	{ valueNumberFormat: '#,##0.00' },
	{ aggregate: 'count' },
	{ aggregate: 'sum' },
	{ destination: { row: 0, col: 0 } },
	{ destination: { row: 3, col: 1 } },
	{ destination: { row: 7, col: 0 } },
];
/** Mostly what the report itself shows, so that looking alike proves nothing. */
const WORDS = [
	'Fruit',
	'Veg',
	'Nuts',
	'Grand Total',
	'North',
	'East',
	'10',
	'30',
	'40',
	'75',
	'1',
	'2',
	'mine',
];

const summary = (p: Peer) => p.edit.workbook.sheets[1]!;
const reportOf = (p: Peer): PivotTable | undefined => summary(p).pivotTables?.[0];
const cellsOf = (p: Peer): Y.Map<unknown> => {
	const sheets = [...p.doc.getMap<Y.Map<Y.Map<unknown>>>('xlsx:sheets').values()];
	return sheets.find((sheet) => sheet.get('props')?.get('name') === 'Summary')!.get('cells')!;
};
const shown = (p: Peer): Record<string, unknown> => {
	const out: Record<string, unknown> = {};
	forEachCell(summary(p), (cell, row, col) => {
		if (cell.value !== null) out[formatAddress({ row, col })] = cell.value;
	});
	return out;
};
const idOf = ({ client, clock }: Y.ID): string => `${client}:${clock}`;

/** The items each kind of transaction made and removed at the peer where it ran. */
interface Ledger {
	madeByPerson: Set<string>;
	removedByPerson: Set<string>;
	madeByBinding: Set<string>;
}

function record(p: Peer, ledger: Ledger): void {
	p.doc.on('afterTransaction', (tr: Y.Transaction) => {
		if (!tr.local) return;
		const own = tr.origin === XLSX_SYNC_ORIGIN;
		const { clientID } = p.doc;
		const made = own ? ledger.madeByBinding : ledger.madeByPerson;
		const to = tr.afterState.get(clientID) ?? 0;
		for (let clock = tr.beforeState.get(clientID) ?? 0; clock < to; clock++)
			made.add(`${clientID}:${clock}`);
		if (own) return;
		for (const [client, runs] of tr.deleteSet.clients)
			for (const { clock, len } of runs)
				for (let n = 0; n < len; n++) ledger.removedByPerson.add(`${client}:${clock + n}`);
	});
}

function play(seed: number): void {
	const next = random(seed);
	const ids = [
		[11, 12, 13],
		[13, 11, 12],
		[12, 13, 11],
		[13, 12, 11],
	][next(4)]!;
	const peers: Peer[] = [];
	for (const id of ids) peers.push(peer(peers.length ? createWorkbook() : book(), peers[0], id));
	sync(...peers);
	const ledger: Ledger = {
		madeByPerson: new Set(),
		removedByPerson: new Set(),
		madeByBinding: new Set(),
	};
	for (const p of peers) record(p, ledger);
	const typed: { address: string; id: string; value: unknown }[] = [];
	const log: string[] = [];
	for (let step = 0; step < 30; step++) {
		const n = next(3);
		const p = peers[n]!;
		const kind = next(13);
		/** An edit that wrote cells again made them that person's: they are followed from there. */
		const from = Y.getState(p.doc.store, p.doc.clientID);
		const follow = (): void => {
			const report = reportOf(p);
			for (const [address, item] of cellsOf(p)._map) {
				const at = parseAddress(address);
				if (!at || item.deleted || item.id.client !== p.doc.clientID || item.id.clock < from)
					continue;
				if (report && rangeContains(report.location, at)) continue;
				const value = getCell(summary(p), at.row, at.col)?.value ?? null;
				if (value !== null) typed.push({ address, id: idOf(item.id), value });
			}
		};
		if (kind < 3) {
			const patch = PATCHES[next(PATCHES.length)]!;
			log.push(`${n} ${JSON.stringify(patch)}`);
			try {
				if (reportOf(p)) p.edit.updatePivotTable(1, NAME, patch);
			} catch {
				log.push('  refused'); // It would cover something.
			}
		} else if (kind < 6) {
			const at = { row: next(12), col: next(6) };
			const report = reportOf(p);
			if (report && rangeContains(report.location, at)) continue;
			const word = WORDS[next(WORDS.length)]!;
			const address = formatAddress(at);
			log.push(`${n} types ${word} in ${address}`);
			p.edit.setCellInput(1, at.row, at.col, word);
			const item = cellsOf(p)._map.get(address)!;
			typed.push({ address, id: idOf(item.id), value: getCell(summary(p), at.row, at.col)?.value });
		} else if (kind === 6) log.push(`${n} undo ${p.room.undo()}`);
		else if (kind === 7) log.push(`${n} redo ${p.room.redo()}`);
		else if (kind === 8) {
			const start = { row: next(11), col: next(5) };
			const end = { row: start.row + 1, col: start.col + 1 };
			log.push(`${n} formats ${formatAddress(start)}:${formatAddress(end)}`);
			const format = () =>
				p.edit.applyStyle(1, [{ start, end }], { font: { bold: next(2) === 1 } });
			if (next(2)) format();
			else p.edit.batch('Format', format);
			follow();
		} else if (kind === 9 && next(2)) {
			const at = next(12);
			log.push(`${n} inserts a row at ${at + 1}`);
			try {
				p.edit.insertRows(1, at, 1);
				follow();
			} catch {
				log.push('  refused'); // It would cut the report.
			}
		} else if (kind === 12) {
			// The text the report showed, typed where it was, in the same step as the move.
			const { location } = reportOf(p) ?? {};
			if (!location) continue;
			const old: { row: number; col: number; text: string }[] = [];
			forEachCell(summary(p), (cell, row, col) => {
				if (cell.value !== null && rangeContains(location, { row, col }))
					old.push({ row, col, text: String(cell.value) });
			});
			const row = location.start.row > 8 ? 0 : 14;
			log.push(`${n} moves to row ${row + 1} and types the old text`);
			try {
				p.edit.batch('Move and type', () => {
					p.edit.updatePivotTable(1, NAME, { destination: { row, col: 0 } });
					for (const cell of old) p.edit.setCellInput(1, cell.row, cell.col, cell.text);
				});
				for (const cell of old) {
					const address = formatAddress(cell);
					const value = getCell(summary(p), cell.row, cell.col)?.value;
					typed.push({ address, id: idOf(cellsOf(p)._map.get(address)!.id), value });
				}
			} catch {
				log.push('  refused'); // It would cover something.
			}
		} else {
			const to = peers[(n + 1 + next(2)) % 3]!;
			log.push(`${n} -> ${peers.indexOf(to)}`);
			Y.applyUpdate(to.doc, Y.encodeStateAsUpdate(p.doc, Y.encodeStateVector(to.doc)));
		}
	}
	const settle = () => sync(...peers);
	settle();
	settle();
	const about = `seed ${seed}\n${log.join('\n')}`;
	const state = Y.encodeStateVector(peers[0]!.doc);
	settle();
	for (const p of peers) {
		expect(Y.encodeStateVector(p.doc), about).toEqual(state);
		expect(p.errors, about).toEqual([]);
		expect(shown(p), about).toEqual(shown(peers[0]!));
		const report = reportOf(p);
		if (report && !pivotOutputMatches(summary(p), report))
			expect(pivotOutputMixed(report), about).toBe(true);
	}
	// The binding takes cells away and never puts any there, so it cannot win over a person.
	expect([...ledger.madeByBinding], about).toEqual([]);
	for (const { address, id, value } of typed) {
		const current = cellsOf(peers[0]!)._map.get(address);
		if (current && !current.deleted && idOf(current.id) === id) {
			const at = parseAddress(address)!;
			for (const p of peers)
				expect(getCell(summary(p), at.row, at.col)?.value, about).toEqual(value);
			continue;
		}
		let taken = ledger.removedByPerson.has(id);
		for (let item = current ?? null; item && !taken && idOf(item.id) !== id; item = item.left)
			taken = ledger.madeByPerson.has(idOf(item.id));
		expect(taken, `${value} in ${address} is lost\n${about}`).toBe(true);
	}
}

describe('random changes by three people', () => {
	it('never lose what somebody typed', () => {
		for (let seed = 1; seed <= RUNS; seed++) play(seed);
	}, 600_000);
});
