// Exact-match lookups into a range many formulas share read it about once per pass.
// `PassCache.findExact` keeps a resumable `ExactSearch` per searched vector; this file pins the
// memory bound (`MAX_INDEXED_CELLS`) and the cost the lookups are held to:
//  - repeated lookups into one range read it about once per pass, not once per lookup;
//  - a range that gets only two lookups per pass (VLOOKUP filled down without $) costs no more than
//    scanning it;
//  - the kept searches of a pass stop at the budget, and the lookups past it scan with the same
//    results;
//  - the answers of the kept searches equal the scan's (the equivalence on random vectors is in
//    `../lookup-index.test.ts`).
import { describe, expect, it } from 'vitest';
import { putCell } from '../../cells';
import { createEditSession } from '../../edit/session';
import type { Workbook } from '../../model';
import { createWorkbook } from '../../workbook';
import { MAX_INDEXED_CELLS, PassCache } from '../pass-cache';
import type { Scalar } from '../values';

type Sheet = Workbook['sheets'][number];

interface Host {
	readCell(sheet: number, row: number, col: number): unknown;
	recalculateAll(): void;
}

/** Cells read while `edit` runs, with the key lookups either answered by the searches or forced to scan. */
function reads(
	build: () => Workbook,
	edit: (wb: Workbook, s: ReturnType<typeof createEditSession>) => void,
	kept: boolean,
) {
	const wb = build();
	const s = createEditSession(wb, { historyLimit: 0, autoRowHeight: false });
	const host = s.calc as unknown as Host;
	if (!kept) Object.defineProperty(host, 'findExact', { value: () => undefined });
	host.recalculateAll();
	let count = 0;
	const readCell = host.readCell;
	Object.defineProperty(host, 'readCell', {
		value(this: Host, sheet: number, row: number, col: number) {
			count++;
			return readCell.call(this, sheet, row, col);
		},
	});
	edit(wb, s);
	return { count, wb };
}

describe('exact-match lookups read a shared range once per pass', () => {
	it('repeated lookups into one range read it about once per pass, not once per lookup', () => {
		const ROWS = 4000;
		const LOOKUPS = 400;
		const build = (): Workbook => {
			const wb = createWorkbook({ sheets: ['Data', 'Calc'] });
			const [data, calc] = wb.sheets as [Sheet, Sheet];
			for (let r = 0; r < ROWS; r++) {
				putCell(data, r, 0, { value: `K${r}` });
				putCell(data, r, 1, { value: r });
			}
			for (let r = 0; r < LOOKUPS; r++) {
				putCell(calc, r, 0, { value: `k${(r * 37) % ROWS}` });
				putCell(calc, r, 1, {
					value: null,
					formula: `VLOOKUP(A${r + 1},Data!$A$1:$B$${ROWS},2,FALSE)`,
				});
			}
			return wb;
		};
		// An edit inside the key column makes every lookup dirty.
		const edit = (wb: Workbook, s: ReturnType<typeof createEditSession>) => {
			s.setCellInput(0, ROWS - 1, 0, 'K0');
			expect((wb.sheets[1] as Sheet).rows.get(0)?.get(1)?.value).toBe(0);
		};
		const scanned = reads(build, edit, false).count;
		const kept = reads(build, edit, true).count;
		// Scanned: each lookup reads to its match, about ROWS / 2 cells on average.
		expect(scanned).toBeGreaterThan((LOOKUPS * ROWS) / 4);
		// Kept: one pass over the keys, then one read per lookup.
		expect(kept).toBeLessThan(3 * ROWS + 4 * LOOKUPS);
	});

	it('a range that gets only two lookups per pass costs no more than scanning it', () => {
		const ROWS = 2000;
		const COPIES = 60;
		const build = (): Workbook => {
			const wb = createWorkbook({ sheets: ['Data', 'Calc'] });
			const [data, calc] = wb.sheets as [Sheet, Sheet];
			for (let r = 0; r < ROWS + COPIES; r++) {
				putCell(data, r, 0, { value: `K${r}` });
				putCell(data, r, 1, { value: r });
			}
			// Each row searches its own shifted range twice, for keys it holds nowhere.
			for (let r = 0; r < COPIES; r++) {
				putCell(calc, r, 0, {
					value: null,
					formula: `VLOOKUP("none",Data!A${r + 1}:B${r + ROWS},2,FALSE)`,
				});
				putCell(calc, r, 1, {
					value: null,
					formula: `VLOOKUP("nil",Data!A${r + 1}:B${r + ROWS},2,FALSE)`,
				});
			}
			return wb;
		};
		const edit = (wb: Workbook, s: ReturnType<typeof createEditSession>) => {
			// A key inside every copy's range makes every lookup dirty.
			s.setCellInput(0, ROWS - 1, 0, 'K9');
			const answer = (wb.sheets[1] as Sheet).rows.get(0)?.get(0)?.value as
				| { error?: string }
				| undefined;
			expect(answer?.error).toBe('#N/A');
		};
		const scanned = reads(build, edit, false).count;
		const kept = reads(build, edit, true).count;
		expect(scanned).toBeGreaterThan(COPIES * ROWS);
		// The first search of a range scans; the second keeps what it reads, which is what a scan reads.
		expect(kept).toBeLessThanOrEqual(scanned);
	});

	it('answers 50 MATCH calls into one range with fewer reads than scanning', () => {
		const build = (): Workbook => {
			const wb = createWorkbook({ sheets: ['S'] });
			for (let r = 0; r < 50; r++) {
				putCell(wb.sheets[0]!, r, 0, { value: `k${r}` });
				putCell(wb.sheets[0]!, r, 1, { value: null, formula: `MATCH("k${49 - r}",$A$1:$A$50,0)` });
			}
			return wb;
		};
		const edit = (wb: Workbook, s: ReturnType<typeof createEditSession>) => {
			s.setCellInput(0, 49, 0, 'k49');
			expect(wb.sheets[0]!.rows.get(0)?.get(1)?.value).toBe(50);
		};
		// Searched from the far end first, each scan reads most of the range; a kept search reads it once.
		expect(reads(build, edit, true).count).toBeLessThan(reads(build, edit, false).count);
	});
});

describe('the searches of a pass are bounded in the cells they keep', () => {
	const cache = (budget?: number) =>
		new PassCache({ active: () => true, cycleReads: () => 0 }, budget);
	const keys = (n: number, prefix: string): Scalar[] =>
		Array.from({ length: n }, (_, i) => `${prefix}${i}`);
	/** A search of `data` for `lookup` through `pass`, counting the cells read. */
	const search = (pass: PassCache, id: string, data: Scalar[], lookup: Scalar) => {
		let read = 0;
		const at = pass.findExact(
			id,
			data.length,
			(i) => (read++, data[i] ?? null),
			lookup,
			false,
			'linguistic',
		);
		return { at, read };
	};

	const retained = (pass: PassCache) =>
		[...pass.searches.values()].reduce((total, entry) => total + (entry?.cells ?? 0), 0);

	it('defaults to a million cells', () => {
		expect(MAX_INDEXED_CELLS).toBe(1_000_000);
	});

	it('stops keeping searches once the pass has read the budget, and answers undefined for the rest', () => {
		const pass = cache(15);
		const a = keys(10, 'a');
		const b = keys(10, 'b');
		// The first search of a vector is a scan (undefined); the second keeps what it reads.
		expect(search(pass, 'a', a, 'a9').at).toBeUndefined();
		expect(search(pass, 'a', a, 'a9')).toEqual({ at: 9, read: 10 });
		// The second vector still finds its last key, but can keep only five more cells.
		expect(search(pass, 'b', b, 'b9').at).toBeUndefined();
		expect(search(pass, 'b', b, 'b9')).toEqual({ at: 9, read: 10 });
		expect(retained(pass)).toBe(15);
		// Past it every further lookup is left to the caller's scan, kept searches included.
		expect(search(pass, 'b', b, 'b3').at).toBeUndefined();
		expect(search(pass, 'a', a, 'a3').at).toBeUndefined();
		expect(search(pass, 'c', keys(10, 'c'), 'c1').at).toBeUndefined();
		expect(search(pass, 'c', keys(10, 'c'), 'c1').at).toBeUndefined();
		expect(pass.searches.size).toBe(2);
	});

	it('shares the last cells between a reverse lookup and a nested read', () => {
		const pass = cache(4);
		const a = keys(6, 'a');
		const b = keys(6, 'b');
		const read = (i: number) => {
			if (i === 4) expect(search(pass, 'b', b, 'b5').at).toBe(5);
			return a[i]!;
		};
		search(pass, 'b', b, 'b5');
		const reverse = () => pass.findExact('a', a.length, read, 'a0', true, 'chars');
		expect(reverse()).toBeUndefined();
		expect(reverse()).toBe(0);
		expect(retained(pass)).toBe(4);
	});

	it('does not charge a new pass for reads unwinding after a clear', () => {
		const pass = cache(2);
		const a = keys(3, 'a');
		search(pass, 'a', a, 'a2');
		expect(
			pass.findExact(
				'a',
				3,
				(i) => {
					if (i === 1) pass.clear();
					return a[i]!;
				},
				'a2',
				false,
				'linguistic',
			),
		).toBe(2);
		expect(retained(pass)).toBe(0);
		search(pass, 'a', a, 'a1');
		expect(search(pass, 'a', a, 'a1').at).toBe(1);
		expect(retained(pass)).toBe(2);
	});

	it('gives the budget back when the pass is cleared', () => {
		const pass = cache(5);
		const a = keys(10, 'a');
		search(pass, 'a', a, 'a9');
		search(pass, 'a', a, 'a9');
		expect(search(pass, 'a', a, 'a1').at).toBeUndefined();
		pass.clear();
		search(pass, 'a', a, 'a9');
		expect(search(pass, 'a', a, 'a9').at).toBe(9);
	});

	it('gives the same engine values when a pass runs out of space as when it always scans', () => {
		const run = (kept: boolean) => {
			const wb = createWorkbook({ sheets: ['S'] });
			const S = wb.sheets[0] as Sheet;
			for (let r = 0; r < 64; r++) {
				putCell(S, r, 0, { value: `a${r}` });
				putCell(S, r, 1, { value: `b${r}` });
			}
			for (let r = 0; r < 12; r++) {
				putCell(S, r, 3, { value: null, formula: `MATCH("a${r}",$A$1:$A$64,0)` });
				putCell(S, r, 4, { value: null, formula: `MATCH("b${63 - r}",$B$1:$B$64,0)` });
			}
			const s = createEditSession(wb, { historyLimit: 0, autoRowHeight: false });
			const pass = cache(kept ? 32 : 0);
			Object.defineProperty(s.calc, 'findExact', { value: pass.findExact.bind(pass) });
			(s.calc as unknown as Host).recalculateAll();
			expect(retained(pass)).toBe(kept ? 32 : 0);
			return JSON.stringify(
				[...S.rows.values()].map((row) => [...row.values()].map((c) => c.value)),
			);
		};
		expect(run(true)).toBe(run(false));
	});
});
