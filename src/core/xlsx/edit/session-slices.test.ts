// Recalculations that pause (`calculationSlice`): only for edits asked for interactively, with
// everything that needs final values finishing them, and announced once when they end.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadWorkbook, saveWorkbook } from '../load/detect';
import { saveLegacyXls } from '../load/legacy-xls';
import { saveXlsb } from '../xlsb/source';
import { getCell, putCell } from '../cells';
import type { Workbook } from '../model';
import { finishCalculation, notePausedCalculation } from '../pending-calculation';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import type { EditSession, WorkbookChange } from './types';

const ROWS = 40;

/** A1 is read by a chain down column B, whose sum is in C1. */
function chain(): Workbook {
	const wb = createWorkbook({ sheets: ['Sheet1', 'Sheet2'] });
	const sheet = wb.sheets[0]!;
	putCell(sheet, 0, 0, { value: 1 });
	putCell(sheet, 0, 1, { formula: 'A1', value: null });
	for (let r = 1; r < ROWS; r++) putCell(sheet, r, 1, { formula: `B${r}+1`, value: null });
	putCell(sheet, 0, 2, { formula: `SUM(B1:B${ROWS})`, value: null });
	putCell(wb.sheets[1]!, 0, 0, { formula: 'Sheet1!C1*2', value: null });
	return wb;
}

const last = (session: EditSession) => getCell(session.workbook.sheets[0]!, ROWS - 1, 1)?.value;
const total = (first: number) => ROWS * first + (ROWS * (ROWS - 1)) / 2;

function open(workbook = chain()) {
	const session = createEditSession(workbook, { calculationSlice: 0 });
	session.calculateNow({ full: true });
	const changes: WorkbookChange[] = [];
	session.onChange((change) => changes.push(change));
	const calculation = session.calculation!;
	const type = (row: number, col: number, text: string) =>
		calculation.interactively(() => session.setCellInput(0, row, col, text));
	return { session, workbook, calculation, changes, type };
}

describe('calculationSlice', () => {
	it('leaves sessions without it, and edits outside `interactively`, synchronous', () => {
		const plain = createEditSession(chain());
		expect(plain.calculation).toBeUndefined();
		plain.setCellInput(0, 0, 0, '5');
		expect(last(plain)).toBe(ROWS + 4);
		const { session, calculation } = open();
		session.setCellInput(0, 0, 0, '5');
		expect(calculation.progress()).toBeUndefined();
		expect(last(session)).toBe(ROWS + 4);
	});

	it('pauses after a slice, keeps the old values and reports what is left', () => {
		const { session, workbook, calculation, changes, type } = open();
		type(0, 0, '5');
		const progress = calculation.progress()!;
		expect(progress.total).toBeGreaterThan(ROWS - 2);
		expect(progress.remaining).toBeGreaterThan(ROWS - 4);
		expect(last(session)).toBe(ROWS);
		expect(workbook.valuesStale).toBe(true);
		expect(changes.map((change) => change.settledCalculation)).toEqual([undefined]);

		expect(calculation.resume(() => 0)).toBe(false);
		expect(calculation.progress()!.remaining).toBeLessThan(progress.remaining);
		expect(calculation.progress()!.total).toBe(progress.total);

		expect(calculation.resume()).toBe(true);
		expect(calculation.progress()).toBeUndefined();
		expect(last(session)).toBe(ROWS + 4);
		expect(workbook.valuesStale).toBeUndefined();
		expect(changes.map((change) => change.settledCalculation)).toEqual([undefined, true]);
		calculation.finish();
		expect(changes).toHaveLength(2);
	});

	it('merges further edits into what is left', () => {
		const { session, calculation, type } = open();
		type(0, 0, '5');
		type(20, 1, '100');
		calculation.interactively(() => session.insertRows(0, 0, 1));
		calculation.interactively(() => session.renameSheet(0, 'Renamed'));
		expect(calculation.progress()).toBeDefined();
		calculation.finish();
		const sheet = session.workbook.sheets[0]!;
		expect(getCell(sheet, 20, 1)?.value).toBe(24);
		expect(getCell(sheet, ROWS, 1)?.value).toBe(100 + ROWS - 21);
		const sum = getCell(sheet, 1, 2)?.value as number;
		expect(getCell(session.workbook.sheets[1]!, 0, 0)?.value).toBe(sum * 2);
	});

	it('undoes and redoes while it runs', () => {
		const { session, calculation, type } = open();
		type(0, 0, '5');
		calculation.interactively(() => session.undo());
		calculation.resume(() => 0);
		calculation.interactively(() => session.redo());
		calculation.interactively(() => session.undo());
		calculation.finish();
		expect(last(session)).toBe(ROWS);
		expect(session.canRedo()).toBe(true);
	});

	it('announces an F9 that paused as started, and as done with its values', () => {
		const { session, calculation, changes } = open();
		calculation.interactively(() => session.calculateNow({ full: true }));
		expect(changes.map((change) => change.viewOnly)).toEqual([true]);
		calculation.finish();
		expect(changes.slice(1)).toEqual([
			{ kind: 'cells', label: 'Calculate now', structural: false },
		]);
	});

	it('finishes first where results are read', () => {
		const reads: [string, (session: EditSession) => unknown, unknown][] = [
			[
				'copy',
				(s) => s.copy(0, { start: { row: ROWS - 1, col: 1 }, end: { row: ROWS - 1, col: 1 } }).tsv,
				`${ROWS + 4}\r\n`,
			],
			[
				'batch',
				(s) => {
					let seen: unknown;
					s.batch('Read', () => (seen = last(s)));
					return seen;
				},
				ROWS + 4,
			],
			[
				'goal seek',
				(s) =>
					s.goalSeek({
						sheet: 0,
						target: { row: ROWS - 1, col: 1 },
						goal: 100,
						changing: { row: 0, col: 0 },
					}) && last(s),
				100,
			],
			['the calculation mode', (s) => (s.setCalcMode('manual'), last(s)), ROWS + 4],
		];
		for (const [name, read, wanted] of reads) {
			const { session, calculation, type } = open();
			type(0, 0, '5');
			expect(calculation.progress(), name).toBeDefined();
			const seen = read(session);
			if (typeof wanted === 'number') expect(seen, name).toBeCloseTo(wanted, 2);
			else expect(seen, name).toBe(wanted);
			expect(calculation.progress(), name).toBeUndefined();
		}
	});

	it('finishes for data tables, which are refreshed once at the end', () => {
		const { session, workbook, calculation, type } = open();
		session.setCellInput(0, 0, 5, '=C1');
		session.setCellInput(0, 1, 4, '7');
		session.createDataTable(0, {
			range: { start: { row: 0, col: 4 }, end: { row: 1, col: 5 } },
			colInput: 'A1',
		});
		expect(getCell(workbook.sheets[0]!, 1, 5)?.value).toBe(total(7));
		type(10, 1, '0');
		type(12, 1, '0');
		calculation.finish();
		const once = createEditSession(structuredClone(workbook));
		once.calculateNow({ full: true });
		expect(getCell(workbook.sheets[0]!, 1, 5)?.value).toBe(
			getCell(once.workbook.sheets[0]!, 1, 5)?.value,
		);
	});

	it('saves final values', async () => {
		for (const format of ['xlsx', 'csv', 'ods'] as const) {
			const { workbook, calculation, type } = open();
			type(0, 0, '5');
			const bytes = await saveWorkbook(workbook, format);
			expect(calculation.progress(), format).toBeUndefined();
			if (format === 'csv') expect(new TextDecoder().decode(bytes)).toContain(`5,5,${total(5)}`);
			if (format === 'xlsx')
				expect(getCell((await loadWorkbook(bytes)).sheets[0]!, 0, 2)?.value).toBe(total(5));
		}
	});

	it.each([
		['xls/workbook-features.xls', saveLegacyXls],
		['xlsb/linked-formulas.xlsb', saveXlsb],
	])('finishes what an edit pauses while the writer of %s loads', async (name, save) => {
		const bytes = readFileSync(new URL(`../__fixtures__/${name}`, import.meta.url));
		const options = { fileName: name };
		const workbook = await loadWorkbook(bytes, options);
		const number = (book: Workbook) =>
			book.sheets
				.flatMap((sheet) => [...sheet.rows.values()].flatMap((row) => [...row.values()]))
				.find((cell) => typeof cell.value === 'number' && cell.formula === undefined)!;
		const saving = save(workbook);
		notePausedCalculation(workbook, () => (number(workbook).value = 4321));
		const saved = await loadWorkbook(await saving, options);
		notePausedCalculation(workbook, undefined);
		expect(number(saved).value).toBe(4321);
	});

	it('hands a workbook to its next session with final values', () => {
		const { workbook, calculation, type } = open();
		type(0, 0, '5');
		const next = createEditSession(workbook, { calculationSlice: 0 });
		expect(calculation.progress()).toBeUndefined();
		expect(last(next)).toBe(ROWS + 4);
		expect(workbook.valuesStale).toBeUndefined();
	});

	it('finishes through the workbook for code that has no session', () => {
		const { session, workbook, type } = open();
		type(0, 0, '5');
		finishCalculation(workbook);
		expect(last(session)).toBe(ROWS + 4);
		finishCalculation(workbook);
	});

	it('pauses for a collaborator and stays paused while a rule has nothing to check', () => {
		const { session, workbook, calculation } = open();
		session.applyExternal(() => {
			getCell(workbook.sheets[0]!, 0, 0)!.value = 5;
			return { label: 'Remote', sheet: 0, cells: [{ sheet: 0, row: 0, col: 0 }] };
		});
		expect(calculation.progress()).toBeDefined();
		expect(session.validate(0, 3, 3, 1)).toMatchObject({ ok: true });
		expect(calculation.progress()).toBeDefined();
		calculation.finish();
		expect(last(session)).toBe(ROWS + 4);
	});
});
