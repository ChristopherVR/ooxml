import { createEditSession } from '../../../xlsx/edit/session';
import { createWorkbook } from '../../../xlsx/workbook';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a combinatoric formula with a huge argument stops at the first overflow',
		limits: { ms: 2000, heapMb: 64 },
		run() {
			const session = createEditSession(createWorkbook(), { recalc: false });
			const at = { sheet: 0, row: 0, col: 0 };
			return [
				'COMBIN(1E9,5E8)',
				'COMBINA(1E9,5E8)',
				'FACT(1E9)',
				'FACTDOUBLE(1E9)',
				'PERMUT(1E9,5E8)',
				'MULTINOMIAL(1E9,1E9)',
			].map((formula) => JSON.stringify(session.calc.evaluateArray(formula, at)));
		},
		expected: Array<string>(6).fill('[[{"error":"#NUM!"}]]'),
	},
];
