// A rollback that undoes steps of mixed scopes gives back the model of each earlier step. The
// `sheetList` snapshot (Insert sheet, Move sheet) keeps the live worksheet objects; a `workbook`
// snapshot used to restore by replacing every worksheet with a clone, so an older `sheetList` step
// then put a stale object back (an undone tab colour came back with the sheet). A `workbook`
// snapshot now restores the live object of each sheet in place.
import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { createEditSession } from './index';
import type { EditSession } from './types';

type Call = (...args: unknown[]) => unknown;
const call = (s: EditSession, method: string, ...args: unknown[]) =>
	((s as unknown as Record<string, Call>)[method] as Call)(...args);
const R = (r0: number, c0: number, r1: number, c1: number) => ({
	start: { row: r0, col: c0 },
	end: { row: r1, col: c1 },
});

/** Two sheets, the first holding a block of numbers for the filter, the sort and the table. */
function twoSheets(): Workbook {
	const workbook = createWorkbook({ sheets: ['Data', 'Other'] });
	for (let r = 0; r < 12; r++)
		for (let c = 0; c < 4; c++) putCell(workbook.sheets[0]!, r, c, { value: (r * 7 + c * 3) % 11 });
	return workbook;
}

/** A deep copy of what an undo has to give back: the sheets, the names and the active sheet. */
const modelOf = (workbook: Workbook) =>
	structuredClone({
		sheets: workbook.sheets,
		definedNames: workbook.definedNames,
		activeSheet: workbook.activeSheet,
	});

describe('undo across sheetList and workbook scoped steps', () => {
	it('filter, freeze, move sheet, add sheet, width, tab colour, sort, table undo and redo exactly', () => {
		const workbook = twoSheets();
		const session = createEditSession(workbook, { autoRowHeight: false, historyLimit: 20 });
		const steps: [string, () => unknown][] = [
			['filter', () => call(session, 'setAutoFilter', 0, R(0, 0, 9, 3))],
			['freeze', () => call(session, 'setFreeze', 1, { rows: 1, cols: 1 })],
			['move sheet', () => call(session, 'moveSheet', 0, 2)],
			['add sheet', () => call(session, 'addSheet', 'New', 0)],
			['width', () => call(session, 'setColumnWidth', 0, [1], 25)],
			['tab colour', () => call(session, 'setTabColor', 1, { rgb: 'FF112233' })],
			[
				'sort',
				() => call(session, 'sort', 0, R(0, 0, 9, 3), [{ col: 1, descending: true }], false),
			],
			['table', () => call(session, 'createTable', 0, R(14, 0, 17, 2), false)],
		];
		const copies = [modelOf(workbook)];
		for (const [, run] of steps) {
			run();
			copies.push(modelOf(workbook));
		}
		for (let i = steps.length; i > 0; i--) {
			expect(session.undo()).toBe(true);
			expect(modelOf(workbook), `undo ${steps[i - 1]![0]}`).toEqual(copies[i - 1]);
		}
		for (let i = 1; i <= steps.length; i++) {
			expect(session.redo()).toBe(true);
			expect(modelOf(workbook), `redo ${steps[i - 1]![0]}`).toEqual(copies[i]);
		}
	});
});
