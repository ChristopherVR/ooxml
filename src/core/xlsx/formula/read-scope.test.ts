import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit';
import { createConditionalFormatEvaluator } from '../layout/cf-evaluator';
import type { ConditionalRule, Workbook } from '../model';
import { createWorkbook, createWorksheet } from '../workbook';
import { putCell } from '../cells';

const ROWS = 100;
const COLS = 4;

const expression = (formula: string, priority: number): ConditionalRule => ({
	type: 'expression',
	formula,
	priority,
	style: { font: { bold: true } },
});

/** Numbers in A, repeating categories in B, formulas in C, a lookup sheet named Data. */
function workbook(): Workbook {
	const wb = createWorkbook();
	const sheet = wb.sheets[0]!;
	for (let r = 0; r < ROWS; r++) {
		putCell(sheet, r, 0, { value: (r * 7) % 23 });
		putCell(sheet, r, 1, { value: `k${r % 4}` });
		putCell(sheet, r, 2, { formula: `A${r + 1}*2`, value: ((r * 7) % 23) * 2 });
	}
	const data = createWorksheet('Data', 2);
	wb.sheets.push(data);
	putCell(data, 0, 0, { value: 10 });
	const rules = [
		expression('A1>AVERAGE($A$1:$A$100)', 1),
		expression('COUNTIF($B$1:$B$100,$B1)>25', 2),
		expression('SUM($A1:$A3)>40', 3),
		expression('VLOOKUP($B1,$B$1:$C$100,2,FALSE)>20', 4),
		expression('SUBTOTAL(109,$A$1:$A$100)>1500', 5),
		expression('$A1>Data!$A$1', 6),
		expression('MATCH($A1,$A$1:$A$100,0)=ROW()', 7),
	];
	rules.forEach((rule) =>
		sheet.conditionalFormats.push({
			ranges: [{ start: { row: 0, col: 0 }, end: { row: ROWS - 1, col: COLS - 1 } }],
			rules: [rule],
		}),
	);
	return wb;
}

type Evaluate = (formula: string, at: { sheet: number; row: number; col: number }) => unknown;

/** Every rule's result at every cell (formats evaluated alone, so each rule shows). */
function grid(wb: Workbook, evaluate: Evaluate): unknown[] {
	const out: unknown[] = [];
	const formats = wb.sheets[0]!.conditionalFormats;
	for (const format of formats) {
		wb.sheets[0]!.conditionalFormats = [format];
		const cf = createConditionalFormatEvaluator(wb, 0, evaluate as never);
		for (let r = 0; r < ROWS + 2; r++) for (let c = 0; c < COLS; c++) out.push(cf.at(r, c));
	}
	wb.sheets[0]!.conditionalFormats = formats;
	return out;
}

describe('CalcEngine.readScope', () => {
	it('gives conditional formats the same results as plain evaluation', () => {
		const wb = workbook();
		const session = createEditSession(wb, {});
		session.calc.recalculateAll();
		const plain = grid(wb, (f, at) => session.calc.evaluate(f, at));
		expect(grid(wb, session.calc.readScope())).toEqual(plain);
		expect(plain.some((v) => v !== undefined)).toBe(true);
	});

	it('drops what it kept after edits, structure changes and renames', () => {
		const wb = workbook();
		const session = createEditSession(wb, {});
		session.calc.recalculateAll();
		const scope = session.calc.readScope();
		let previous: unknown[] = [];
		/** The scope agrees with plain evaluation, and (when `changes`) the edit was visible. */
		const same = (changes = true) => {
			const now = grid(wb, scope);
			expect(now).toEqual(grid(wb, (f, at) => session.calc.evaluate(f, at)));
			if (changes) expect(now).not.toEqual(previous);
			previous = now;
		};
		same();
		session.setCellInput(0, 4, 0, '1000');
		same();
		session.setCellInput(0, 2, 1, 'k1');
		same();
		session.setCellInput(0, 0, 0, '30');
		same();
		session.setCellInput(1, 0, 0, '-5');
		same();
		session.insertRows(0, 3, 2);
		same();
		session.renameSheet(1, 'Info');
		same(false);
		session.setCellInput(1, 0, 0, '500');
		same();
	});

	it('drops what it kept after edits in manual calculation mode', () => {
		const wb = workbook();
		const session = createEditSession(wb, {});
		session.calc.recalculateAll();
		session.setCalcMode('manual');
		const scope = session.calc.readScope();
		const before = grid(wb, scope);
		session.setCellInput(0, 0, 0, '999');
		const after = grid(wb, scope);
		expect(after).toEqual(grid(wb, (f, at) => session.calc.evaluate(f, at)));
		expect(after).not.toEqual(before);
	});

	it('keeps relative reads bounded and correct past its entry limit', () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		for (let r = 0; r < 6000; r++) putCell(sheet, r, 0, { value: r % 10 });
		const session = createEditSession(wb, {});
		const scope = session.calc.readScope();
		for (let r = 0; r < 5998; r++) {
			const at = { sheet: 0, row: r, col: 1 };
			const formula = `SUM(A${r + 1}:A${r + 3})`;
			expect(scope(formula, at)).toBe(session.calc.evaluate(formula, at));
		}
	});
});
