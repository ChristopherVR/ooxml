import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { loadWorkbook, saveWorkbook } from '../load';
import { isCellError, type CellValue, type Workbook } from '../model';
import { engine } from './test-helpers';

// Desktop Excel calculated and saved these formulas; cached values are the independent oracle.
const fixture = () => readFileSync(new URL('./__fixtures__/acot-precision.xlsx', import.meta.url));

function check(actual: CellValue | undefined, expected: CellValue, formula: string): void {
	if (isCellError(expected)) {
		expect(isCellError(actual) ? actual.error : actual, formula).toBe(expected.error);
	} else if (typeof expected === 'number' && expected !== 0) {
		expect(typeof actual, formula).toBe('number');
		// Compare relative error, so substituting zero for a tiny nonzero result always fails.
		expect((actual as number) / expected, formula).toBeCloseTo(1, 12);
	} else expect(actual, formula).toBe(expected);
}

describe('Excel ACOT and ACOTH precision', () => {
	it('matches native recalculation and preserves it in the saved workbook', async () => {
		const bytes = fixture();
		const workbook = await loadWorkbook(bytes);
		const sheet = workbook.sheets[0]!;
		const expected = Array.from({ length: 62 }, (_, row) => {
			const cell = getCell(sheet, row, 0);
			expect(cell?.formula).toMatch(/^ACOTH?\(/u);
			expect(cell?.value).not.toBeNull();
			return { formula: cell!.formula!, value: cell!.value };
		});
		const matches = (actual: Workbook) => {
			for (const [row, entry] of expected.entries()) {
				const cell = getCell(actual.sheets[0]!, row, 0);
				expect(cell?.formula).toBe(entry.formula);
				check(cell?.value, entry.value, entry.formula);
			}
		};
		engine(workbook).recalculateAll();
		matches(workbook);
		const reopened = await loadWorkbook(await saveWorkbook(workbook, 'xlsx'));
		matches(reopened);
	});
});
