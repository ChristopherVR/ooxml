import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { createEditSession } from '../edit/index';
import { createWorkbook } from '../workbook';
import { ChangeLog } from './change-log';

const at = (row: number, col: number) => ({ start: { row, col }, end: { row, col } });

describe('ChangeLog', () => {
	it('lists the areas noted after a generation until a reset', () => {
		const log = new ChangeLog();
		log.note(1, 0, at(0, 0));
		log.note(2, 1, at(5, 5));
		expect(log.since(0)).toEqual([
			{ sheet: 0, range: at(0, 0) },
			{ sheet: 1, range: at(5, 5) },
		]);
		expect(log.since(1)).toEqual([{ sheet: 1, range: at(5, 5) }]);
		expect(log.since(2)).toEqual([]);
		log.reset(3);
		expect(log.wants(3)).toBe(false);
		log.note(3, 0, at(1, 1));
		expect(log.since(2)).toBeUndefined();
		expect(log.since(3)).toEqual([]);
	});

	it('starts over once too many areas are noted', () => {
		const log = new ChangeLog();
		for (let i = 0; i < 20_001; i++) log.note(1, 0, at(i, 0));
		expect(log.since(0)).toBeUndefined();
	});
});

describe('CalcEngine.changedSince', () => {
	function session() {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let r = 0; r < 5; r++) {
			putCell(sheet, r, 0, { value: r });
			putCell(sheet, r, 1, { value: 0, formula: `A${r + 1}*2` });
		}
		putCell(sheet, 0, 3, { value: 2 });
		putCell(sheet, 0, 4, { value: 0, formula: 'SEQUENCE(D1)' });
		const s = createEditSession(wb, {});
		s.calc.recalculateAll();
		return s;
	}
	const reaches = (areas: readonly { range: ReturnType<typeof at> }[], row: number, col: number) =>
		areas.some(
			({ range: r }) =>
				row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col,
		);

	it('lists the edited cells, the formulas they reach and the spills that moved', () => {
		const s = session();
		let from = s.calc.generation();
		s.setCellInput(0, 2, 0, '10');
		let areas = s.calc.changedSince(from)!;
		expect(reaches(areas, 2, 0)).toBe(true);
		expect(reaches(areas, 2, 1)).toBe(true);
		expect(reaches(areas, 3, 1)).toBe(false);
		from = s.calc.generation();
		s.setCellInput(0, 0, 3, '4');
		areas = s.calc.changedSince(from)!;
		expect(reaches(areas, 3, 4)).toBe(true);
		from = s.calc.generation();
		s.setCellInput(0, 0, 3, '1');
		expect(reaches(s.calc.changedSince(from)!, 3, 4)).toBe(true);
		expect(s.calc.changedSince(s.calc.generation())).toEqual([]);
	});

	it('reports that anything may have changed after full, structural and manual changes', () => {
		const s = session();
		const cases: (() => void)[] = [
			() => s.calc.recalculateAll(),
			() => s.insertRows(0, 1, 1),
			() => s.calc.invalidate(),
			() => {
				s.setCalcMode('manual');
				s.setCellInput(0, 0, 0, '3');
				s.setCalcMode('auto');
			},
		];
		for (const change of cases) {
			const from = s.calc.generation();
			change();
			expect(s.calc.changedSince(from)).toBeUndefined();
		}
	});

	it('keeps nothing when a recalculation fails', () => {
		const s = session();
		const from = s.calc.generation();
		const engine = s.calc as unknown as { runWithin: (...args: unknown[]) => void };
		const run = engine.runWithin;
		engine.runWithin = () => {
			throw new Error('stop');
		};
		try {
			expect(() => s.calc.recalculateFrom([{ sheet: 0, row: 0, col: 0 }])).toThrow('stop');
		} finally {
			engine.runWithin = run;
		}
		expect(s.calc.changedSince(from)).toBeUndefined();
	});
});
