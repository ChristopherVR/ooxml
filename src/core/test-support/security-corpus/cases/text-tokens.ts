import { spellingTokens } from '../../../text/spelling-tokens';
import { createWorkbook } from '../../../xlsx/workbook';
import { createEditSession } from '../../../xlsx/edit/session';
import { nextGroupName } from '../../../xlsx/edit/group-drawings';
import { importAsTable } from '../../../xlsx/links/get-data';
import { csvToWorkbook } from '../../../xlsx/load/csv';
import type { SecurityCase } from '../case';

// Trims written as end-anchored regexes (`/x+$/`) retry at every start in a run of `x` that does
// not reach the end, so a long run held the thread quadratically. Each is now a linear scan.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a word with a long run of apostrophes costs spell checking in proportion to its length',
		limits: { ms: 1_000, heapMb: 256 },
		run: () => ({ words: spellingTokens(`a${"'".repeat(200_000)}x`).length }),
		expected: { words: 1 },
	},
	{
		name: 'a Get Data source named with a long run of apostrophes gets a sheet name quickly',
		limits: { ms: 2_000, heapMb: 256 },
		run() {
			const wb = createWorkbook({ sheets: ['Main'] });
			const source = csvToWorkbook('A\n1\n', { sheetName: `a${"'".repeat(200_000)}b` });
			importAsTable(createEditSession(wb), source);
			return { sheets: wb.sheets.length };
		},
		expected: { sheets: 2 },
	},
	{
		name: 'a group base name with a long run of blanks is numbered quickly',
		limits: { ms: 1_000, heapMb: 256 },
		run() {
			const sheet = createWorkbook({ sheets: ['A'] }).sheets[0]!;
			return { length: nextGroupName(sheet, `G${'\t'.repeat(200_000)}x`).length };
		},
		expected: { length: 200_004 },
	},
];
