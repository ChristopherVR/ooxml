// Whatever the user does while a sliced recalculation runs, the workbook ends with exactly the
// values the same edits give when every recalculation runs to its end at once.
import { expect, test } from 'vitest';
import type { CellAddress } from '../address';
import { getCell, spillAnchorOf } from '../cells';
import { CIRCULAR_REFERENCE_WARNING } from '../formula/index';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import type { EditSession } from './types';

const ROWS = 14;
const COLS = 7;
const NOW = new Date(Date.UTC(2026, 0, 15, 12));

type Random = () => number;
const seeded = (seed: number): Random => {
	let state = seed >>> 0;
	return () => {
		state = (state + 0x6d2b79f5) >>> 0;
		let t = Math.imul(state ^ (state >>> 15), 1 | state);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
	};
};
const below = (random: Random, n: number): number => Math.floor(random() * n);
const pick = <T>(random: Random, from: readonly T[]): T => from[below(random, from.length)]!;

const letter = (col: number): string => String.fromCharCode(65 + col);
const name = (at: CellAddress): string => `${letter(at.col)}${at.row + 1}`;
const cell = (random: Random): CellAddress => ({
	row: below(random, ROWS),
	col: below(random, COLS),
});
const area = (random: Random): string => {
	const [a, b] = [cell(random), cell(random)];
	return `${name({ row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) })}:${name({
		row: Math.min(ROWS, Math.max(a.row, b.row)),
		col: Math.max(a.col, b.col),
	})}`;
};

interface Mix {
	spills: boolean;
	cycles: boolean;
	/** Edits also change the calculation mode, iterate and use data tables. */
	modes: boolean;
}

/** A formula for `at`; without `cycles` it reads only cells above, so it cannot loop. */
function formula(random: Random, at: CellAddress, mix: Mix): string {
	const ref = (): string => {
		if (mix.cycles || at.row === 0) return name(cell(random));
		return name({ row: below(random, at.row), col: below(random, COLS) });
	};
	const range = (): string =>
		mix.cycles || at.row < 2 ? area(random) : `A1:${letter(below(random, COLS))}${at.row}`;
	const other = (): string => `${pick(random, ['Data', 'Calc'])}!${ref()}`;
	const plain = [
		() => `=${ref()}+${ref()}`,
		() => `=${ref()}*2-${other()}`,
		() => `=SUM(${range()})`,
		() => `=IF(${ref()}>${below(random, 9)},${ref()},${other()})`,
		() => `=IFERROR(VLOOKUP(${ref()},${range()},1,FALSE),-1)`,
		() => `=ROUND(NOW(),2)+${ref()}`,
		() => `=INDIRECT("${ref()}")+1`,
		() => `=OFFSET(${ref()},1,0)`,
		() => `=INDEX(${range()},1,1)&"x"`,
		() => `=COUNTIF(${range()},">2")+${ref()}`,
		() => `=Total+${ref()}`,
	];
	const spilling = [
		() => `=SEQUENCE(${1 + below(random, 4)},${1 + below(random, 3)})`,
		() => `=SEQUENCE(MOD(ABS(N(${ref()})),4)+1)`,
		() => `=SORT(${range()})`,
		() => `=SUM(${ref()}#)`,
		() => `=TRANSPOSE(${range()})`,
	];
	return pick(random, mix.spills && random() < 0.4 ? spilling : plain)();
}

const input = (random: Random, at: CellAddress, mix: Mix): string => {
	if (random() < 0.45) return String(below(random, 12));
	if (random() < 0.08) return '';
	return formula(random, at, mix);
};

function build(seed: number, mix: Mix): Workbook {
	const random = seeded(seed);
	const workbook = createWorkbook({ sheets: ['Data', 'Calc'] });
	workbook.definedNames.push({ name: 'Total', formula: 'SUM(Data!$A$1:$B$3)' });
	const session = createEditSession(workbook, { recalc: false });
	for (let sheet = 0; sheet < 2; sheet++)
		for (let i = 0; i < 45; i++) {
			const at = cell(random);
			try {
				session.setCellInput(sheet, at.row, at.col, input(random, at, mix));
			} catch {
				// A cell another formula fills.
			}
		}
	return workbook;
}

type Edit = (session: EditSession) => unknown;

/** The next edit, the same for both sessions. */
function edit(random: Random, mix: Mix, names: string[]): Edit {
	const sheet = below(random, 2);
	const at = cell(random);
	const count = 1 + below(random, 2);
	const many = { start: at, end: { row: at.row + 2, col: at.col + 1 } };
	const text = input(random, at, mix);
	const edits: Edit[] = [
		(s) => s.clearRange(sheet, many, 'contents'),
		(s) => s.applyStyle(sheet, [many], { font: { bold: true } }),
		(s) => s.applyStyle(sheet, [many], { alignment: { wrapText: true } }),
		(s) => s.setRowHeight(sheet, [at.row, at.row + 1], 'auto'),
		(s) => s.insertRows(sheet, at.row, count),
		(s) => s.deleteRows(sheet, at.row, count),
		(s) => s.insertColumns(sheet, at.col, 1),
		(s) => s.deleteColumns(sheet, at.col, 1),
		(s) => s.undo(),
		(s) => s.undo(),
		(s) => s.redo(),
		(s) => s.calculateNow(),
		(s) => s.calculateNow({ full: true }),
		(s) => s.calculateSheet(sheet),
		(s) => s.setHidden(sheet, 'row', [at.row], random() < 2),
		(s) => s.fill(sheet, { start: at, end: at }, many),
		(s) =>
			s.batch('Both', () => {
				s.setCellInput(sheet, at.row, at.col, text);
				s.setCellInput(1 - sheet, at.row, at.col, '3');
			}),
		(s) =>
			s.applyExternal(() => {
				const found = getCell(s.workbook.sheets[sheet]!, at.row, at.col);
				if (!found || found.formula !== undefined) return undefined;
				found.value = 5;
				return { label: 'Remote', cells: [{ sheet, ...at }] };
			}),
	];
	const next = `Data${names.length}`;
	edits.push((s) => s.renameSheet(0, next));
	names.push(next);
	if (mix.modes)
		edits.push(
			(s) => s.setCalcMode('manual'),
			(s) => s.setCalcMode('auto'),
			(s) => s.setCalcMode('auto'),
			(s) => {
				// The setting has no session method, so whoever changes it finishes first.
				s.calculation?.finish();
				if (s.workbook.iterate) delete s.workbook.iterate;
				else s.workbook.iterate = { count: 7, delta: 0.001 };
				s.calculateNow();
			},
		);
	if (random() < 0.55) return (s) => s.setCellInput(sheet, at.row, at.col, text);
	return pick(random, edits);
}

const values = (workbook: Workbook): string[] =>
	workbook.sheets.flatMap((sheet) =>
		[...sheet.rows]
			.flatMap(([row, cells]) =>
				[...cells].map(([col, cell]) => ({ row, col, ...cell, spill: spillAnchorOf(cell) })),
			)
			.sort((a, b) => a.row - b.row || a.col - b.col)
			.map(
				(c) =>
					`${sheet.name}!${letter(c.col)}${c.row + 1} ${c.formula ?? ''} ${JSON.stringify(c.value)} ${JSON.stringify(c.spill)}`,
			),
	);

const heights = (workbook: Workbook): unknown =>
	workbook.sheets.map((sheet) => [...sheet.rowInfo].sort(([a], [b]) => a - b));

const circular = (session: EditSession): string[] =>
	session.calc
		.circularCells()
		.map((at) => `${at.sheet}!${name(at)}`)
		.sort();

const attempt = (run: () => unknown): string => {
	try {
		run();
		return '';
	} catch (error) {
		return String(error);
	}
};

function compare(seed: number, mix: Mix, edits: number): number {
	const options = { calcOptions: { now: () => NOW }, autoRowHeight: true };
	const once = createEditSession(build(seed, mix), options);
	const sliced = createEditSession(build(seed, mix), { ...options, calculationSlice: 0 });
	const calculation = sliced.calculation!;
	const random = seeded(seed * 7919);
	const names: string[] = [];
	let merged = 0;
	for (let i = 0; i < edits; i++) {
		const next = edit(random, mix, names);
		const paused = !!calculation.progress();
		const wanted = attempt(() => next(once));
		expect(
			attempt(() => calculation.interactively(() => next(sliced))),
			`seed ${seed}, edit ${i}`,
		).toBe(wanted);
		if (paused && calculation.progress()) merged++;
		// Zero to three slices of one formula each before the next edit.
		for (let n = below(random, 4); n > 0; n--) calculation.resume(() => 0);
		if (random() < 0.2) {
			calculation.finish();
			expect(calculation.progress()).toBeUndefined();
			expect(values(sliced.workbook), `seed ${seed}, edit ${i}`).toEqual(values(once.workbook));
			expect(!!sliced.workbook.valuesStale).toBe(!!once.workbook.valuesStale);
		}
	}
	calculation.finish();
	expect(values(sliced.workbook), `seed ${seed}, end`).toEqual(values(once.workbook));
	expect(heights(sliced.workbook), `seed ${seed}, end`).toEqual(heights(once.workbook));
	expect(circular(sliced)).toEqual(circular(once));
	// A circular reference that another edit removed before the calculation reached it goes unsaid.
	expect(once.workbook.warnings).toEqual(expect.arrayContaining(sliced.workbook.warnings));
	if (circular(once).length) expect(sliced.workbook.warnings).toContain(CIRCULAR_REFERENCE_WARNING);
	return merged;
}

const RUNS = Number(process.env['SLICE_RUNS'] ?? 40);

test.each([
	['plain formulas', { spills: false, cycles: false, modes: false }],
	['circular references', { spills: false, cycles: true, modes: false }],
	['dynamic arrays', { spills: true, cycles: false, modes: false }],
	['everything', { spills: true, cycles: true, modes: true }],
])('sliced and whole recalculation agree: %s', (_name, mix) => {
	let merged = 0;
	for (let seed = 1; seed <= RUNS; seed++) merged += compare(seed, mix, 30);
	// The edits did meet a paused recalculation.
	expect(merged).toBeGreaterThan(RUNS / 4);
});
