// Analysis ToolPak date functions given ranges, against results recorded from Excel
// (scripts/office/xlsx/record-xlsx-date-spill.ps1, __fixtures__/excel-date-spill-results.json).
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { isCellError, type CellValue } from '../model';
import { needsArrayEvaluation } from './array-context';
import { book, engine } from './test-helpers';

interface Recorded {
	formula: string;
	values: string[];
	hasSpill: boolean;
}

const recorded = JSON.parse(
	readFileSync(
		fileURLToPath(new URL('./__fixtures__/excel-date-spill-results.json', import.meta.url)),
		'utf8',
	),
) as Recorded[];

// Excel's results for a multi-cell reference mixed with a computed array are position-dependent
// junk after an initial #VALUE! (docs/parity-checklist.md); the engine gives #VALUE! for the call.
const MIXED = /^=(NETWORKDAYS(\.INTL)?\(A2[:#]|YEARFRAC\(A2[:#]|PRICEDISC|EDATE\(A2:A4,\{)/;

// Not matched yet: DATE with a huge month and TIME with huge hours (Excel #NUM!), and TAKE, which
// Excel returns as a reference (so EDATE(TAKE(...)) is #VALUE!). See docs/parity-checklist.md.
const OTHER = /^=(DATE\(2023,A2#|TIME\(A2#|EDATE\(TAKE)/;

const shown = (v: CellValue): string => (isCellError(v) ? v.error : v === null ? '' : String(v));

describe('range arguments of the Analysis ToolPak date functions match Excel', () => {
	for (const entry of recorded) {
		if ((MIXED.test(entry.formula) && entry.hasSpill) || OTHER.test(entry.formula)) continue;
		it(entry.formula, () => {
			const wb = book({
				A2: '=SEQUENCE(3,1,44927,31)',
				B2: '=SEQUENCE(3,1,1,1)',
				C2: '=TEXT(SEQUENCE(3,1,44927,31),"yyyy-mm-dd")',
				E2: entry.formula as `=${string}`,
			});
			engine(wb).recalculateAll();
			const ws = wb.sheets[0]!;
			const got = [0, 1, 2].map((i) => getCell(ws, 1 + i, 4)?.value ?? null);
			const gotText = got.map(shown);
			entry.values.forEach((want, i) => {
				const have = gotText[i] as string;
				const wantNum = Number(want);
				if (want !== '' && !Number.isNaN(wantNum) && !Number.isNaN(Number(have)))
					expect(Number(have)).toBeCloseTo(wantNum, 4);
				else expect(have).toBe(want);
			});
			// Nothing beyond the recorded values.
			for (let i = entry.values.length; i < 3; i++) expect(gotText[i]).toBe('');
		});
	}
});

describe('a reference at a single-value date parameter needs no dynamic-array flag', () => {
	it.each([
		'=EDATE(A2:INDEX(A2:A4,3),1)',
		'=EDATE(Table1[Date],1)',
		'=EDATE(A2:A4 A3:B3,1)',
		'=EDATE((A2,A4),1)',
		'=YEARFRAC(A2,B2,A2:A3)',
	])('%s', (formula) => {
		expect(needsArrayEvaluation(formula)).toBe(false);
	});
	it('still flags a computed array', () => {
		expect(needsArrayEvaluation('=EDATE(A2:A4*1,1)')).toBe(true);
	});
});
