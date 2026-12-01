// The evaluator resizes a short sum_range of SUMIF and AVERAGEIF from its top-left cell to the
// criteria range's shape, and LOOKUP reads a short result_vector at the matched position, so those
// formulas also depend on the area read past the argument (graph.ts `resizedArea`, a dynamic
// precedent). Without it an edit in that part left the formula stale until a full recalculation
// or a reopen.
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { createEditSession } from '../edit/index';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';

const display = (v: unknown): unknown =>
	v && typeof v === 'object' && 'error' in v ? (v as { error: string }).error : (v ?? null);
const at = (wb: Workbook, r: number, c: number): unknown =>
	display(getCell(wb.sheets[0]!, r, c)?.value);

/** A session over the inputs, an edit, and the cells now and after a full recalculation. */
function session(inputs: [number, number, string][]) {
	const wb = createWorkbook({ sheets: ['S'] });
	const s = createEditSession(wb, { historyLimit: 0, autoRowHeight: false });
	for (const [r, c, t] of inputs) s.setCellInput(0, r, c, t);
	const input = (r: number, c: number, t: string) => s.setCellInput(0, r, c, t);
	const liveAndFull = (cells: [number, number][]) => {
		const live = cells.map(([r, c]) => at(wb, r, c));
		s.calculateNow({ full: true });
		return { live, full: cells.map(([r, c]) => at(wb, r, c)) };
	};
	return { session: s, input, liveAndFull, workbook: wb };
}

/** A1:A4 = 1, 9, 2, 3 and B1:B4 = 10, 20, 30, 40. */
const TABLE: [number, number, string][] = [
	[0, 0, '1'],
	[1, 0, '9'],
	[2, 0, '2'],
	[3, 0, '3'],
	[0, 1, '10'],
	[1, 1, '20'],
	[2, 1, '30'],
	[3, 1, '40'],
];

describe('a function that reads past its literal range argument', () => {
	const cases: [string, string, [number, number, string]][] = [
		['SUMIF with a one-cell sum_range (sums B1:B4)', '=SUMIF(A1:A4,"<5",B1)', [2, 1, '300']],
		['SUMIF with a two-cell sum_range (sums B1:B4)', '=SUMIF(A1:A4,"<5",B1:B2)', [3, 1, '400']],
		['AVERAGEIF with a one-cell average_range', '=AVERAGEIF(A1:A4,"<5",B1)', [2, 1, '300']],
		['LOOKUP with a one-cell result_vector (reads B2)', '=LOOKUP(3,A3:A4,B1)', [1, 1, '333']],
	];
	for (const [title, formula, [r, c, text]] of cases) {
		it(`${title}: an edit in the part it reads recalculates it`, () => {
			const { input, liveAndFull } = session([...TABLE, [0, 3, formula]]);
			input(r, c, text);
			const { live, full } = liveAndFull([[0, 3]]);
			expect(live).toEqual(full);
		});
	}

	it('LOOKUP whose resized result vector covers its own cell is no circular reference (a dynamic precedent)', () => {
		// B2 = LOOKUP(2,A1:A2,B1) reads B1 (the match is A1); B1:B2 is only what it may read.
		const { input, liveAndFull, workbook } = session([
			[0, 0, '2'],
			[1, 0, '3'],
			[0, 1, '7'],
			[1, 1, '=LOOKUP(2,A1:A2,B1)'],
			[2, 1, '=B2+1'],
		]);
		expect([at(workbook, 1, 1), at(workbook, 2, 1)]).toEqual([7, 8]);
		input(0, 1, '8');
		const { live, full } = liveAndFull([
			[1, 1],
			[2, 1],
		]);
		expect(live).toEqual([8, 9]);
		expect(full).toEqual(live);
		expect(workbook.warnings).toEqual([]);
	});

	// LOOKUP reads as many result cells as the lookup vector has, along the result's own axis.
	// The cases above use vertical vectors only; these two take the other branch of each.
	it('LOOKUP with a horizontal lookup vector and a one-cell result (A1:D1 has 4 cells, so F1 reads F1:F4): editing F3 recalculates it', () => {
		const { input, liveAndFull, workbook } = session([
			[0, 0, '1'],
			[0, 1, '2'],
			[0, 2, '3'],
			[0, 3, '4'],
			[0, 5, '10'],
			[1, 5, '20'],
			[2, 5, '30'],
			[3, 5, '40'],
			[6, 0, '=LOOKUP(3,A1:D1,F1)'],
		]);
		expect(at(workbook, 6, 0)).toBe(30);
		input(2, 5, '333');
		const { live, full } = liveAndFull([[6, 0]]);
		expect(full).toEqual([333]);
		expect(live).toEqual(full);
	});

	it('LOOKUP with a short horizontal result vector (C6:D6 is read as C6:F6): editing E6 recalculates it', () => {
		const { input, liveAndFull, workbook } = session([
			[0, 0, '1'],
			[1, 0, '2'],
			[2, 0, '3'],
			[3, 0, '4'],
			[5, 2, '10'],
			[5, 3, '20'],
			[5, 4, '30'],
			[5, 5, '40'],
			[7, 0, '=LOOKUP(3,A1:A4,C6:D6)'],
		]);
		expect(at(workbook, 7, 0)).toBe(30);
		input(5, 4, '333');
		const { live, full } = liveAndFull([[7, 0]]);
		expect(full).toEqual([333]);
		expect(live).toEqual(full);
	});

	it('SUMIF with a structured reference as a short sum_range (T1[V] is F2 only, read as F2:F5): editing F4 recalculates it', () => {
		const { session: s, workbook: wb } = session(TABLE);
		// T1 is F1:F2 (header V, one data row); F3:F5 lie below the table, outside it.
		s.setCellInput(0, 0, 5, 'V');
		[10, 20, 30, 40].forEach((v, i) => s.setCellInput(0, i + 1, 5, String(v)));
		s.createTable(0, { start: { row: 0, col: 5 }, end: { row: 1, col: 5 } }, true);
		wb.sheets[0]!.tables[0]!.name = 'T1';
		s.setCellInput(0, 0, 3, '=SUMIF(A1:A4,"<5",T1[V])');
		expect(at(wb, 0, 3)).toBe(10 + 30 + 40); // A1:A4 = 1, 9, 2, 3 picks F2, F4, F5
		s.setCellInput(0, 3, 5, '300');
		const live = at(wb, 0, 3);
		s.calculateNow({ full: true });
		expect({ live, full: at(wb, 0, 3) }).toEqual({ live: 10 + 300 + 40, full: 10 + 300 + 40 });
	});

	it('registers the area read as a dynamic precedent, not a static one', () => {
		const wb = createWorkbook({ sheets: ['Data'] });
		putCell(wb.sheets[0]!, 0, 3, { value: null, formula: 'SUMIF(A1:A4,"<5",B1)' });
		const s = createEditSession(wb, { historyLimit: 0 });
		s.calculateNow({ full: true });
		type Area = {
			sheet: number;
			range: { start: { row: number; col: number }; end: { row: number; col: number } };
		};
		const [node] = (
			s.calc as unknown as { allNodes(): { deps: Area[]; dynamicDeps: Area[] }[] }
		).allNodes();
		const at = (r0: number, c0: number, r1: number, c1: number): Area => ({
			sheet: 0,
			range: { start: { row: r0, col: c0 }, end: { row: r1, col: c1 } },
		});
		expect(node!.deps).toEqual([at(0, 0, 3, 0), at(0, 1, 0, 1)]); // A1:A4 and B1
		expect(node!.dynamicDeps).toEqual([at(0, 1, 3, 1)]); // B1:B4
	});
});
