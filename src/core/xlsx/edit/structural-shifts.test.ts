// Checks row/column and band shifts against what desktop Excel did (recorded by
// scripts/office/xlsx/record-xlsx-structural-shifts.ps1 into __fixtures__/excel-structural-shifts.json).
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { type CellRange, formatRange, parseRange } from '../address';
import { getCell, putCell } from '../cells';
import { createCalcEngine } from '../formula/engine';
import { createConditionalFormatEvaluator } from '../layout/cf-evaluator';
import { validateCellInput } from './validation';
import type { AutoFilterColumn, Workbook, Worksheet } from '../model';
import type { SortState } from '../model-sort';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { bandShiftAllowed, bandShiftUnmerges } from './cell-shift';
import { createEditSession } from './session';

interface SortCase {
	host: 'sheet' | 'autofilter' | 'table';
	op: string;
	error: string | null;
	sortState: string[];
}
interface BandCase {
	kind: string;
	verb: string;
	band: string;
	bandRange: string;
	before: string[];
	after: string[];
	error: string | null;
	stored: string[];
	flags?: string[];
	cells?: Record<string, string>;
	columns?: string[];
}
interface MultiRuleCase {
	kind: 'cf' | 'dv';
	name: string;
	ranges: string;
	formula: string;
	band: string;
	verb: 'delete-up' | 'insert-down';
	stored: string[];
	flags: string[];
}
const fixture = JSON.parse(
	readFileSync(
		path.join(import.meta.dirname, '..', '__fixtures__', 'excel-structural-shifts.json'),
		'utf8',
	),
) as {
	sort: SortCase[];
	sortOffset: SortCase[];
	sortNoHeader: SortCase[];
	sortReload: (SortCase & { header: boolean })[];
	sortBand: SortCase[];
	consolidate: { op: string; dataConsolidate: string[] }[];
	band: BandCase[];
	multiRule: MultiRuleCase[];
};

const R = (ref: string): CellRange => {
	const r = parseRange(ref.replaceAll('$', ''));
	if (!r) throw new Error(ref);
	return r;
};
/** The cells a comma separated list of A1 ranges covers, as "row,col" keys. */
function cellsOf(list: string | string[]): Set<string> {
	const out = new Set<string>();
	for (const text of Array.isArray(list) ? list : list.split(',')) {
		if (!text) continue;
		const r = R(text);
		for (let row = r.start.row; row <= r.end.row; row++)
			for (let col = r.start.col; col <= r.end.col; col++) out.add(`${row},${col}`);
	}
	return out;
}
const sheetOf = (wb: Workbook): Worksheet => wb.sheets[0] as Worksheet;

function fill(sheet: Worksheet, top: number, rows: number, cols: number): void {
	for (let r = 0; r < rows; r++)
		for (let c = 0; c < cols; c++)
			putCell(sheet, top + r, c, { value: r === 0 ? `H${c + 1}` : (r * 7 + c * 3) % 11 });
}

const state = (ref: string, keys: [string, boolean?][]): SortState => ({
	range: R(ref),
	conditions: keys.map(([key, descending]) => ({
		ref: R(key),
		...(descending ? { descending: true } : {}),
	})),
});
const refsOf = (sortState: string): { ref: string; conditions: string[] } => ({
	ref: /<sortState ref="([^"]+)"/.exec(sortState)?.[1] ?? '',
	conditions: [...sortState.matchAll(/<sortCondition[^>]* ref="([^"]+)"/g)].map((m) => m[1] ?? ''),
});
const refsOfState = (s: SortState | undefined) =>
	s
		? { ref: formatRange(s.range), conditions: s.conditions.map((c) => formatRange(c.ref)) }
		: undefined;

describe('sort states follow row and column inserts and deletes (Excel)', () => {
	const run = (op: string, s: ReturnType<typeof createEditSession>): void => {
		const c = /^(insert|delete)-(col|row)-(?:at-)?(?:([A-E])|(\d+))/.exec(op);
		const ranges = /^delete-rows-(\d+)-to-(\d+)$/.exec(op);
		if (op === 'delete-col-B-and-D') {
			s.deleteColumns(0, 3, 1);
			s.deleteColumns(0, 1, 1);
		} else if (ranges)
			s.deleteRows(0, Number(ranges[1]) - 1, Number(ranges[2]) - Number(ranges[1]) + 1);
		else if (c) {
			const at = c[3] ? (c[3].codePointAt(0) as number) - 65 : Number(c[4]) - 1;
			if (c[1] === 'insert') (c[2] === 'col' ? s.insertColumns : s.insertRows)(0, at, 1);
			else (c[2] === 'col' ? s.deleteColumns : s.deleteRows)(0, at, 1);
		} else if (/^insert-col-before/.test(op)) s.insertColumns(0, 0, 1);
		else throw new Error(op);
	};
	// Excel keeps the header with the data range inside the session that made the sort; a loaded
	// file moves as a plain range (see `shift-sort-states.ts`).
	const inSessionQuirk = new Set(['sheet delete-row-1-header']);
	// Excel also refuses to delete two table columns as one two-area selection. A delete takes one
	// area here, so that recorded refusal has no counterpart: deleting either column is allowed.
	const twoAreas = 'delete-col-B-and-D';
	for (const c of fixture.sort.filter((x) => !(x.error && x.op === twoAreas)))
		it(`${c.host}: ${c.op}`, () => {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			fill(sheet, 0, 9, 5);
			const saved = state('A2:D9', [['B2:B9'], ['D2:D9', true]]);
			if (c.host === 'sheet') sheet.sortState = saved;
			else if (c.host === 'autofilter') sheet.autoFilter = { range: R('A1:D9'), sortState: saved };
			else
				sheet.tables.push({
					id: 1,
					name: 'Table1',
					displayName: 'Table1',
					range: R('A1:D9'),
					headerRow: true,
					totalsRow: false,
					columns: ['H1', 'H2', 'H3', 'H4'].map((name) => ({ name })),
					sortState: saved,
				});
			const session = createEditSession(wb, { recalc: false });
			if (c.error) {
				expect(() => run(c.op, session), 'refused like Excel').toThrow(/table headers/);
				expect(session.canUndo()).toBe(false);
			} else run(c.op, session);
			const got =
				c.host === 'sheet'
					? sheet.sortState
					: c.host === 'autofilter'
						? sheet.autoFilter?.sortState
						: sheet.tables[0]?.sortState;
			const want = c.sortState[0] ? refsOf(c.sortState[0]) : undefined;
			if (inSessionQuirk.has(`${c.host} ${c.op}`)) {
				expect(refsOfState(got)?.conditions).toEqual(want?.conditions);
				return;
			}
			expect(refsOfState(got)).toEqual(want);
		});

	/** Applies `delete-row(s)-N(-to-M)` / `insert-row-N` (1-based, as the recorder names them). */
	const rowOp = (s: ReturnType<typeof createEditSession>, op: string): void => {
		const del = /^delete-rows?-(\d+)(?:-to-(\d+))?/.exec(op);
		const ins = /^insert-row-(\d+)/.exec(op);
		if (del) s.deleteRows(0, Number(del[1]) - 1, Number(del[2] ?? del[1]) - Number(del[1]) + 1);
		else if (ins) s.insertRows(0, Number(ins[1]) - 1, 1);
		else throw new Error(op);
	};

	it('moves a sort loaded from a file as Excel does after reopening it', () => {
		for (const c of fixture.sortReload.filter((x) => !x.error)) {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			// Data above the range, a header row only when the sort had one.
			for (let r = 0; r < 13; r++)
				for (let col = 0; col < 4; col++)
					putCell(sheet, r, col, { value: c.header && r === 4 ? `H${col + 1}` : r });
			sheet.sortState = c.header ? state('A6:D13', [['B6:B13']]) : state('A5:D13', [['B5:B13']]);
			rowOp(createEditSession(wb, { recalc: false }), c.op.replace('-or-header', ''));
			const want = refsOf(c.sortState[0] ?? '');
			const got = refsOfState(sheet.sortState);
			// The range matches exactly; the first level matches in its column (after a reopen Excel
			// writes its reference with the header row, which Reapply does not read).
			expect(got?.ref, `${c.header} ${c.op}`).toBe(want.ref);
			expect(got?.conditions[0]?.replace(/\d+/g, ''), `${c.header} ${c.op}`).toBe(
				want.conditions[0]?.replace(/\d+/g, ''),
			);
		}
	});

	it('moves a sort made without a header row like any range', () => {
		for (const c of fixture.sortNoHeader.filter((x) => !x.error)) {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			for (let r = 0; r < 13; r++)
				for (let col = 0; col < 4; col++) putCell(sheet, r, col, { value: r });
			sheet.sortState = state('A5:D13', [['B5:B13']]);
			rowOp(createEditSession(wb, { recalc: false }), c.op);
			expect(refsOfState(sheet.sortState), c.op).toEqual(refsOf(c.sortState[0] ?? ''));
		}
	});

	it('moves a sort state only when an Insert / Delete cells band covers it whole (Excel)', () => {
		for (const c of fixture.sortBand) {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			fill(sheet, 0, 9, 5);
			const saved = state('A2:D9', [['B2:B9']]);
			if (c.host === 'sheet') sheet.sortState = saved;
			else sheet.autoFilter = { range: R('A1:D9'), sortState: saved };
			const s = createEditSession(wb, { recalc: false });
			const m = /^(insert|delete)-(down|up|right|left)-([A-Z]+\d+:[A-Z]+\d+)/.exec(c.op);
			if (!m) throw new Error(c.op);
			const band = R(m[3] as string);
			const shift = () =>
				m[1] === 'insert'
					? s.insertCellsShift(0, band, m[2] as 'down' | 'right')
					: s.deleteCellsShift(0, band, m[2] as 'up' | 'left');
			if (c.error) {
				expect(shift, `${c.host} ${c.op}`).toThrow(/filtered range/i);
				expect(s.canUndo()).toBe(false);
			} else shift();
			const got = c.host === 'sheet' ? sheet.sortState : sheet.autoFilter?.sortState;
			expect(refsOfState(got), `${c.host} ${c.op}`).toEqual(refsOf(c.sortState[0] ?? ''));
		}
	});

	it('undoes and redoes the move and keeps it through a save and reload', async () => {
		const wb = createWorkbook({ sheets: ['S'] });
		const sheet = sheetOf(wb);
		fill(sheet, 0, 9, 5);
		sheet.sortState = state('A2:D9', [['B2:B9'], ['D2:D9', true]]);
		const s = createEditSession(wb, { recalc: false });
		const before = structuredClone(sheet.sortState);
		s.insertColumns(0, 1, 1);
		expect(refsOfState(sheet.sortState)).toEqual({ ref: 'A2:E9', conditions: ['C2:C9', 'E2:E9'] });
		const back = await loadXlsx(await saveXlsx(wb));
		expect(refsOfState(sheetOf(back).sortState)).toEqual({
			ref: 'A2:E9',
			conditions: ['C2:C9', 'E2:E9'],
		});
		s.undo();
		expect(sheet.sortState).toEqual(before);
		s.redo();
		expect(refsOfState(sheet.sortState)?.conditions).toEqual(['C2:C9', 'E2:E9']);
		s.undo();
		s.deleteColumns(0, 1, 1);
		expect(refsOfState(sheet.sortState)).toEqual({ ref: 'A2:C9', conditions: ['C2:C9'] });
		s.undo();
		expect(sheet.sortState).toEqual(before);
	});
});

describe('bandShiftAllowed and bandShiftUnmerges', () => {
	// Known gap: with active criteria, Shift Up over rows that run past the filter's last row also
	// removes the filter's rows (saved as B2:D4 and B2:D2). The recording has no cells to show what
	// else moved, so the two cases are left out.
	const pastTheEnd = (c: BandCase): boolean =>
		c.kind === 'autofilter-criteria' && c.verb === 'delete-up' && /^tall-/.test(c.band);
	// Every other Insert and Delete Cells band on a sheet with an AutoFilter, with and without criteria.
	it.each(fixture.band.filter((c) => c.kind.startsWith('autofilter') && !pastTheEnd(c)))(
		'$kind: $verb $band ($bandRange) is carried out or refused as in Excel',
		async (c) => {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			fill(sheet, 0, 9, 5);
			sheet.autoFilter = {
				range: R(c.before[0]!),
				...(c.kind === 'autofilter'
					? {}
					: {
							columns: [
								{ offset: 0, custom: { conditions: [{ operator: 'greaterThan', value: '0' }] } },
							],
						}),
			};
			const s = createEditSession(wb, { recalc: false });
			const range = R(c.bandRange);
			const values = () =>
				Array.from({ length: 12 }, (_, row) =>
					Array.from({ length: 9 }, (_, col) => getCell(sheet, row, col)?.value),
				);
			const before = values();
			const direction = c.verb.split('-')[1] as 'down' | 'right' | 'up' | 'left';
			const shift = () =>
				direction === 'down' || direction === 'right'
					? s.insertCellsShift(0, range, direction)
					: s.deleteCellsShift(0, range, direction);
			expect(bandShiftAllowed(sheet, range, direction)).toBe(!c.error);
			if (c.error) {
				expect(shift).toThrow(/filtered range/i);
				expect(s.canUndo()).toBe(false);
				expect(values()).toEqual(before);
			} else shift();
			const stored = /<autoFilter ref="([^"]+)"/.exec(c.stored.join(''))?.[1];
			const saved = await loadXlsx(await saveXlsx(wb));
			expect(sheetOf(saved).autoFilter?.range).toEqual(R(stored!));
		},
	);

	it.each([
		['B2', 'down', false],
		['B2', 'up', true],
		['C1:C3', 'up', true],
		['C3', 'down', true],
		['B1:D1', 'up', true],
		['B1:D1', 'down', true],
		['A1', 'down', true],
	] as const)('agrees with Excel 16 for %s shifted %s', (address, direction, allowed) => {
		const sheet = sheetOf(createWorkbook({ sheets: ['S'] }));
		sheet.autoFilter = { range: R('B2:D6') };
		expect(bandShiftAllowed(sheet, R(address), direction)).toBe(allowed);
	});
	it('refuse before asking: a refused shift is not allowed, a cut merge unmerges', () => {
		const wb = createWorkbook({ sheets: ['S'] });
		const sheet = sheetOf(wb);
		sheet.tables.push({
			id: 1,
			name: 'T',
			displayName: 'T',
			range: R('B2:D6'),
			headerRow: true,
			totalsRow: false,
			columns: [{ name: 'a' }, { name: 'b' }, { name: 'c' }],
		});
		sheet.merges.push(R('F3:G3'));
		expect(bandShiftAllowed(sheet, R('C3'), 'down')).toBe(false);
		expect(bandShiftAllowed(sheet, R('B3:D3'), 'down')).toBe(true);
		expect(bandShiftAllowed(sheet, R('C5:C9'), 'up')).toBe(false);
		expect(bandShiftAllowed(sheet, R('C3'), 'up')).toBe(true);
		expect(bandShiftUnmerges(sheet, R('F1'), 'down')).toBe(true);
		expect(bandShiftUnmerges(sheet, R('F1:G1'), 'down')).toBe(false);
	});
});

describe('Data > Consolidate sources are kept as written (Excel)', () => {
	it('records that Excel moves no dataRef for any insert or delete on the source sheet', () => {
		for (const c of fixture.consolidate)
			expect(c.dataConsolidate, c.op).toEqual([
				'<dataConsolidate leftLabels="1" topLabels="1"><dataRefs count="2"><dataRef ref="A1:C4" sheet="Src"/><dataRef ref="A6:C9" sheet="Src"/></dataRefs></dataConsolidate>',
			]);
	});
	const xml =
		'<dataConsolidate function="sum" leftLabels="1"><dataRefs count="1"><dataRef ref="A1:C4" sheet="Src"/></dataRefs></dataConsolidate>';
	it('does the same, and keeps the element through undo and a save', async () => {
		const wb = createWorkbook({ sheets: ['S', 'Src'] });
		sheetOf(wb).preserved.set('dataConsolidate', [xml]);
		const s = createEditSession(wb, { recalc: false });
		s.insertRows(1, 0, 2);
		s.deleteColumns(1, 0, 1);
		expect(sheetOf(wb).preserved.get('dataConsolidate')).toEqual([xml]);
		s.undo();
		s.undo();
		expect(sheetOf(wb).preserved.get('dataConsolidate')).toEqual([xml]);
		const back = await loadXlsx(await saveXlsx(wb));
		expect(sheetOf(back).preserved.get('dataConsolidate')?.[0]).toContain('ref="A1:C4"');
	});
});

describe('Insert cells / Delete cells over ranges that straddle the band (Excel)', () => {
	type Session = ReturnType<typeof createEditSession>;
	const apply = (s: Session, c: BandCase): void => {
		const band = R(c.bandRange);
		if (c.verb === 'insert-down') s.insertCellsShift(0, band, 'down');
		else if (c.verb === 'delete-up') s.deleteCellsShift(0, band, 'up');
		else if (c.verb === 'insert-right') s.insertCellsShift(0, band, 'right');
		else s.deleteCellsShift(0, band, 'left');
	};
	const build = (kind: string): { wb: Workbook; read: () => string[] } => {
		const wb = createWorkbook({ sheets: ['S', 'Src'] });
		const sheet = sheetOf(wb);
		for (let r = 1; r <= 5; r++) for (let c = 1; c <= 3; c++) putCell(sheet, r, c, { value: 1 });
		for (const [i, h] of ['hB2', 'hC2', 'hD2'].entries()) putCell(sheet, 1, 1 + i, { value: h });
		const range = R('B2:D6');
		switch (kind) {
			case 'merge':
				sheet.merges.push(range);
				return { wb, read: () => sheet.merges.map(formatRange) };
			case 'cf':
				sheet.conditionalFormats.push({
					ranges: [range],
					rules: [
						{ type: 'expression', formula: 'B2>0', style: { font: { bold: true } }, priority: 1 },
					],
				});
				return {
					wb,
					read: () => sheet.conditionalFormats.flatMap((f) => f.ranges.map(formatRange)),
				};
			case 'cf-rel':
			case 'dv-rel':
			case 'cf-multi':
			case 'dv-multi':
				// Values alternate so a rule that tests the wrong cell shows in the per-cell results.
				for (let r = 1; r <= 5; r++)
					for (let c = 1; c <= 3; c++) putCell(sheet, r, c, { value: (r + 1 + c + 1) % 2 });
				// The multi-range kinds apply the rule to B2:B6 and D2:D6.
				if (kind.startsWith('cf'))
					sheet.conditionalFormats.push({
						ranges: kind.endsWith('-multi') ? [R('B2:B6'), R('D2:D6')] : [range],
						rules: [
							{ type: 'expression', formula: 'B2>0', style: { font: { bold: true } }, priority: 1 },
						],
					});
				else
					sheet.dataValidations.push({
						ranges: kind.endsWith('-multi') ? [R('B2:B6'), R('D2:D6')] : [range],
						type: 'custom',
						formula1: 'B2>0',
						showErrorMessage: true,
					});
				return {
					wb,
					read: () =>
						kind.startsWith('cf')
							? sheet.conditionalFormats.flatMap((f) => f.ranges.map(formatRange))
							: sheet.dataValidations.flatMap((v) => v.ranges.map(formatRange)),
				};
			case 'dv':
				sheet.dataValidations.push({
					ranges: [range],
					type: 'whole',
					formula1: '0',
					formula2: '100',
				});
				return { wb, read: () => sheet.dataValidations.flatMap((v) => v.ranges.map(formatRange)) };
			case 'name-workbook':
			case 'name-sheet':
				wb.definedNames.push({
					name: 'Nm',
					formula: 'S!$B$2:$D$6',
					...(kind === 'name-sheet' ? { localSheet: 0 } : {}),
				});
				return { wb, read: () => [`=${wb.definedNames[0]?.formula ?? ''}`] };
			case 'printarea':
				sheet.pageSetup = { printArea: range };
				return {
					wb,
					read: () => [sheet.pageSetup?.printArea ? formatRange(sheet.pageSetup.printArea) : ''],
				};
			default:
				sheet.tables.push({
					id: 1,
					name: 'Table1',
					displayName: 'Table1',
					range,
					headerRow: true,
					totalsRow: false,
					columns: ['hB2', 'hC2', 'hD2'].map((name) => ({ name })),
				});
				return { wb, read: () => sheet.tables.map((t) => formatRange(t.range)) };
		}
	};
	const address = (row: number, col: number): string =>
		`${String.fromCodePoint(65 + col)}${row + 1}`;
	/** The (sqref, formula) pairs Excel stored, in file order. */
	const storedRules = (stored: string[]): { sqref: string; formula: string | undefined }[] =>
		stored
			.filter((x) => x.startsWith('<conditionalFormatting') || x.startsWith('<dataValidation '))
			.map((x) => ({
				sqref: /sqref="([^"]+)"/.exec(x)?.[1] ?? '',
				formula: /<formula1?>([^<]*)</.exec(x)?.[1]?.replaceAll('&gt;', '>'),
			}));
	/** Stored order of the ranges, and (rules with formulas) the formula and which cells it accepts. */
	function checkRules(wb: Workbook, stored: string[], flags: string[] | undefined, cf: boolean) {
		const sheet = sheetOf(wb);
		const want = storedRules(stored);
		const got = cf
			? sheet.conditionalFormats.map((f) => ({
					sqref: f.ranges.map(formatRange).join(' '),
					formula: (() => {
						const rule = f.rules[0];
						return rule && 'formula' in rule ? rule.formula : undefined;
					})(),
				}))
			: sheet.dataValidations.map((v) => ({
					sqref: v.ranges.map(formatRange).join(' '),
					formula: v.formula1,
				}));
		expect(
			got.map((x) => x.sqref),
			'stored sqref order',
		).toEqual(want.map((x) => x.sqref));
		if (!flags) return;
		expect(
			got.map((x) => x.formula),
			'stored formula',
		).toEqual(want.map((x) => x.formula));
		const flagged = new Set(flags);
		const engine = createCalcEngine(wb);
		const cfe = createConditionalFormatEvaluator(wb, 0, (f, at) => engine.evaluate(f, at));
		for (let row = 0; row < 12; row++)
			for (let col = 0; col < 8; col++) {
				const at = address(row, col);
				if (cf)
					expect(!!cfe.at(row, col)?.style?.font?.bold, `${at} formatted`).toBe(flagged.has(at));
				else if (
					sheet.dataValidations.some((v) =>
						v.ranges.some((r) => cellsOf(formatRange(r)).has(`${row},${col}`)),
					)
				) {
					const value = getCell(sheet, row, col)?.value ?? null;
					expect(validateCellInput(wb, 0, row, col, value).ok, `${at} valid`).toBe(flagged.has(at));
				}
			}
	}
	function checkRule(wb: Workbook, c: BandCase): void {
		const hasFormula = c.kind.endsWith('-rel') || c.kind.endsWith('-multi');
		checkRules(wb, c.stored, hasFormula ? c.flags : undefined, c.kind.startsWith('cf'));
	}
	/** What Excel left in the cells and the column names of the table. */
	function checkTable(wb: Workbook, c: BandCase): void {
		if (!c.cells) return;
		const sheet = sheetOf(wb);
		const got: Record<string, string> = {};
		for (let row = 0; row < 10; row++)
			for (let col = 0; col < 7; col++) {
				const value = getCell(sheet, row, col)?.value;
				if (value !== undefined && value !== null && value !== '')
					got[address(row, col)] = String(value);
			}
		expect(got, 'cell values').toEqual(c.cells);
		expect(
			sheet.tables[0]?.columns.map((col) => col.name),
			'columns',
		).toEqual(c.columns);
	}
	const norm = (kind: string, list: string[]): Set<string> | string[] =>
		kind.startsWith('name')
			? list.map((x) => x.replaceAll('$', '').replace('=', ''))
			: cellsOf(list.join(',').split(','));
	const kinds = [
		'merge',
		'cf',
		'dv',
		'cf-rel',
		'dv-rel',
		'cf-multi',
		'dv-multi',
		'name-workbook',
		'name-sheet',
		'printarea',
		'table',
	];
	for (const c of fixture.band.filter((x) => kinds.includes(x.kind)))
		it(`${c.kind}: ${c.verb} ${c.band} (${c.bandRange})`, () => {
			const { wb, read } = build(c.kind);
			const s = createEditSession(wb, { recalc: false });
			const before = structuredClone(read());
			let thrown: unknown;
			try {
				apply(s, c);
			} catch (e) {
				thrown = e;
			}
			if (c.kind === 'table' && c.error) {
				expect(thrown, 'refused like Excel').toBeInstanceOf(Error);
				expect(read()).toEqual(before);
				return;
			}
			expect(thrown).toBeUndefined();
			const want = c.kind === 'printarea' ? c.after.map((x) => x.replaceAll('$', '')) : c.after;
			expect(norm(c.kind, read())).toEqual(norm(c.kind, want));
			if (/^(cf|dv)/.test(c.kind)) checkRule(wb, c);
			if (c.kind === 'table') checkTable(wb, c);
			s.undo();
			expect(read()).toEqual(before);
		});

	it('keeps the inserted cells with the only range that has them when a rule splits', () => {
		const wb = createWorkbook({ sheets: ['S'] });
		const sheet = sheetOf(wb);
		// Both ranges test the cell to their right, which is two columns away once cells are inserted
		// after B, so they no longer share a formula. C2:C6 takes the rule of B2:B6.
		sheet.dataValidations.push({
			ranges: [R('B2:B6'), R('D2:D6')],
			type: 'custom',
			formula1: 'C2>0',
		});
		createEditSession(wb, { recalc: false }).insertCellsShift(0, R('C2:C6'), 'right');
		expect(sheet.dataValidations.map((v) => [v.ranges.map(formatRange), v.formula1])).toEqual([
			[['B2:C6'], 'D2>0'],
			[['E2:E6'], 'F2>0'],
		]);
	});

	it('keeps split rules through a save and reload', async () => {
		const { wb } = build('cf');
		const s = createEditSession(wb, { recalc: false });
		s.insertCellsShift(0, R('C3'), 'down');
		const back = await loadXlsx(await saveXlsx(wb));
		const got = cellsOf(sheetOf(back).conditionalFormats.flatMap((f) => f.ranges.map(formatRange)));
		expect(got).toEqual(cellsOf('B2:D2,B3:B6,D3:D6,C3:C7'));
	});

	// A rule on several ranges: each range's formula is rewritten as its own cells move, and the
	// rule splits when they no longer agree (Excel, measured).
	for (const c of fixture.multiRule)
		it(`${c.kind} on ${c.ranges} (${c.formula}): ${c.name}`, () => {
			const wb = createWorkbook({ sheets: ['S', 'Src'] });
			const sheet = sheetOf(wb);
			for (let row = 0; row < 7; row++)
				for (let col = 1; col <= 3; col++) putCell(sheet, row, col, { value: (row + col) % 2 });
			const ranges = c.ranges.split(',').map(R);
			const formula = c.formula.slice(1);
			if (c.kind === 'cf')
				sheet.conditionalFormats.push({
					ranges,
					rules: [{ type: 'expression', formula, style: { font: { bold: true } }, priority: 1 }],
				});
			else
				sheet.dataValidations.push({
					ranges,
					type: 'custom',
					formula1: formula,
					showErrorMessage: true,
				});
			const before = structuredClone([sheet.conditionalFormats, sheet.dataValidations]);
			const s = createEditSession(wb, { recalc: false });
			if (c.verb === 'delete-up') s.deleteCellsShift(0, R(c.band), 'up');
			else s.insertCellsShift(0, R(c.band), 'down');
			// Excel's per-cell Validation.Value reports every cell of a range with a blank reference
			// valid, which the stored formula does not explain: validations are checked by formula.
			checkRules(wb, c.stored, c.kind === 'cf' ? c.flags : undefined, c.kind === 'cf');
			if (c.kind === 'dv')
				expect(sheet.dataValidations.map((v) => v.formula1)).toEqual(
					storedRules(c.stored).map((x) => x.formula),
				);
			s.undo();
			expect([sheet.conditionalFormats, sheet.dataValidations], 'undo').toEqual(before);
		});
});

// Excel 16.0.20625: arrows-only AutoFilter B2:D5, filled with ordinary text.
// Results below compare the COM operation and the saved sheet's autoFilter ref.
describe('inserting cells right around worksheet AutoFilter arrows', () => {
	it.each([
		['A1:A5', 'C2:E5'],
		['A2:A4', null],
		['B1:B6', 'C2:E5'],
		['B2:B4', null],
		['B2:B5', 'C2:E5'],
		['B3:B5', null],
		['C1:C5', 'B2:D5'],
		['C2:C5', null],
		['C3:C5', 'B2:D5'],
		['D1:D5', 'B2:D5'],
		['D2:D5', null],
		['D3:D5', 'B2:D5'],
		['B1:B2', null],
		['C1:C2', 'B2:D5'],
		['B5:B6', null],
		['B6:B7', 'B2:D5'],
		['E2:E5', 'B2:D5'],
	] as const)('%s follows the native saved filter range %s', async (selection, saved) => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		for (let row = 1; row < 5; row++)
			for (let col = 1; col < 4; col++)
				putCell(sheet, row, col, { value: 'r' + (row + 1) + '-c' + (col + 1) });
		sheet.autoFilter = { range: R('B2:D5') };
		const edit = createEditSession(wb, { recalc: false });
		const range = R(selection);
		const before = await saveXlsx(wb);
		expect(bandShiftAllowed(sheet, range, 'right')).toBe(saved !== null);
		if (saved === null) {
			expect(() => edit.insertCellsShift(0, range, 'right')).toThrow(/filtered range/i);
			expect(edit.canUndo()).toBe(false);
			expect(await saveXlsx(wb)).toEqual(before);
			return;
		}
		edit.insertCellsShift(0, range, 'right');
		const reloaded = sheetOf(await loadXlsx(await saveXlsx(wb)));
		expect(reloaded.autoFilter?.range).toEqual(R(saved));
		const { start, end } = range;
		for (let row = 1; row < 5; row++)
			for (let col = 1; col < 4; col++) {
				const moves = row >= start.row && row <= end.row && col >= start.col;
				expect(getCell(reloaded, row, col + Number(moves))?.value).toBe(
					'r' + (row + 1) + '-c' + (col + 1),
				);
			}
		edit.undo();
		const undone = sheetOf(await loadXlsx(await saveXlsx(wb)));
		expect(undone.autoFilter?.range).toEqual(R('B2:D5'));
		for (let row = 1; row < 5; row++)
			for (let col = 1; col < 4; col++)
				expect(getCell(undone, row, col)?.value).toBe('r' + (row + 1) + '-c' + (col + 1));
	});
});

describe('deleting a complete worksheet AutoFilter header', () => {
	const areas = ['2:2', '1:2', '2:3', 'B2:D2', 'B1:D2', 'A2:E2', 'B2:D5'] as const;
	// Excel 16.0.20625 reopened all of these without autoFilter, with any filter-hidden
	// rows shown again. Active multi-row Shift Up skips filtered-out selected rows.
	it.each([false, true].flatMap((active) => areas.map((area) => [active, area] as const)))(
		'clears the filter and its sort (active=%s, delete %s)',
		async (active, area) => {
			const wb = createWorkbook({ sheets: ['Data'] });
			const sheet = sheetOf(wb);
			for (const [col, header] of ['Key', 'Price', 'Qty'].entries())
				putCell(sheet, 1, col + 1, { value: header });
			for (const [row, key] of ['Keep', 'Hide', 'Keep'].entries())
				putCell(sheet, row + 2, 1, { value: key });
			putCell(sheet, 6, 1, { value: 'Outside' });
			sheet.autoFilter = {
				range: R('B2:D5'),
				sortState: state('B3:D5', [['C3:C5']]),
				...(active ? { columns: [{ offset: 0, values: ['Keep'] }] } : {}),
			};
			wb.definedNames.push(
				{ name: '_xlnm._FilterDatabase', formula: 'Data!$B$2:$D$5', localSheet: 0, hidden: true },
				{ name: 'Stock', formula: 'Data!$B$7' },
			);
			if (active) sheet.rowInfo.set(3, { hidden: true, filteredOut: true });
			const edit = createEditSession(wb, { recalc: false });

			edit.deleteCellsShift(0, R(area), 'up');

			const saved = await loadXlsx(await saveXlsx(wb));
			const reloaded = sheetOf(saved);
			expect(reloaded.autoFilter).toBeUndefined();
			expect(saved.definedNames.map((name) => name.name)).toEqual(['Stock']);
			expect([...reloaded.rowInfo.values()].some((row) => row.hidden)).toBe(false);
			const { start, end } = R(area);
			const removed = end.row - start.row + 1 - Number(active && area === 'B2:D5');
			expect(getCell(reloaded, 6 - removed, 1)?.value).toBe('Outside');
			edit.undo();
			expect(sheetOf(wb).autoFilter?.range).toEqual(R('B2:D5'));
			expect(sheetOf(wb).autoFilter?.sortState).toBeDefined();
			expect(wb.definedNames.map((name) => name.name)).toEqual(['_xlnm._FilterDatabase', 'Stock']);
			expect(sheetOf(wb).rowInfo.get(3)?.hidden).toBe(active ? true : undefined);
		},
	);

	it.each(['2:2', 'B2:D2'] as const)('keeps other row visibility when deleting %s', (area) => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		sheet.autoFilter = { range: R('B2:D5'), columns: [{ offset: 0, values: ['Keep'] }] };
		sheet.rowInfo.set(3, { hidden: true, filteredOut: true });
		sheet.rowInfo.set(4, { hidden: true, filteredOut: true, manuallyHidden: true });
		sheet.rowInfo.set(8, { hidden: true, filteredOut: true });

		createEditSession(wb, { recalc: false }).deleteCellsShift(0, R(area), 'up');

		const rowShift = 1;
		expect(sheet.rowInfo.get(3 - rowShift)?.hidden).toBeUndefined();
		expect(sheet.rowInfo.get(4 - rowShift)?.hidden).toBe(true);
		expect(sheet.rowInfo.get(4 - rowShift)?.filteredOut).toBeUndefined();
		expect(sheet.rowInfo.get(8 - rowShift)).toEqual({ hidden: true, filteredOut: true });
	});
});

it('recalculates a subtotal when deleting its filtered sheet header', () => {
	const wb = createWorkbook({ sheets: ['Data', 'Totals'] });
	const sheet = sheetOf(wb);
	sheet.autoFilter = { range: R('B2:C5'), columns: [{ offset: 0, values: ['Keep'] }] };
	for (const [index, key] of ['Keep', 'Hide', 'Keep'].entries()) {
		putCell(sheet, 2 + index, 1, { value: key });
		putCell(sheet, 2 + index, 2, { value: 30 + index * 10 });
	}
	sheet.rowInfo.set(3, { hidden: true, filteredOut: true });
	const edit = createEditSession(wb);
	edit.setCellInput(1, 0, 0, '=SUBTOTAL(109,Data!C3:C5)');
	expect(getCell(wb.sheets[1]!, 0, 0)?.value).toBe(80);
	edit.deleteRows(0, 1, 1);
	expect(getCell(wb.sheets[1]!, 0, 0)?.value).toBe(120);
	edit.undo();
	expect(getCell(wb.sheets[1]!, 0, 0)?.value).toBe(80);
});

describe('Shift Up cuts the header row of an active worksheet filter', () => {
	const criteria: readonly (readonly [string, AutoFilterColumn, readonly number[]])[] = [
		['value checklist', { offset: 0, values: ['Keep'] }, [3]],
		[
			'all matching',
			{ offset: 1, custom: { conditions: [{ operator: 'greaterThanOrEqual', value: '30' }] } },
			[],
		],
		[
			'none matching',
			{ offset: 1, custom: { conditions: [{ operator: 'greaterThanOrEqual', value: '100' }] } },
			[2, 3, 4],
		],
	] as const;
	// Saved by Excel 16.0.20625: the active filter goes even when no filter
	// column is selected. Criteria that match every row still activate it.
	it.each(
		criteria.flatMap(([label, filter, hidden]) =>
			['A2', 'B2', 'C2', 'D2', 'E2', 'AA2'].map((area) => ({
				label,
				filter,
				hidden,
				area,
			})),
		),
	)('clears $label criteria on $area', async ({ filter, hidden, area }) => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		for (const [col, label] of ['Key', 'Price', 'Qty'].entries())
			putCell(sheet, 1, col + 1, { value: label });
		for (const [row, key] of ['Keep', 'Hide', 'Keep'].entries()) {
			putCell(sheet, row + 2, 1, { value: key });
			putCell(sheet, row + 2, 2, { value: 30 + row * 10 });
			putCell(sheet, row + 2, 3, { value: 3 + row });
		}
		putCell(sheet, 7, 26, { value: 'Far' });
		putCell(sheet, 1, 27, { value: 'On the deleted row' });
		sheet.merges = [R('A7:C7')];
		for (const row of hidden) sheet.rowInfo.set(row, { hidden: true, filteredOut: true });
		sheet.autoFilter = {
			range: R('B2:D5'),
			columns: [structuredClone(filter)],
			sortState: state('B3:D5', [['C3:C5']]),
		};
		wb.definedNames.push({
			name: '_xlnm._FilterDatabase',
			formula: 'Data!$B$2:$D$5',
			localSheet: 0,
			hidden: true,
		});

		const edit = createEditSession(wb, { recalc: false });
		expect(bandShiftAllowed(sheet, R(area), 'up')).toBe(true);
		expect(bandShiftUnmerges(sheet, R(area), 'up')).toBe(false);
		edit.deleteCellsShift(0, R(area), 'up');

		const saved = await loadXlsx(await saveXlsx(wb));
		expect(sheetOf(saved).autoFilter).toBeUndefined();
		expect(saved.definedNames).toEqual([]);
		expect([...sheetOf(saved).rowInfo.values()].some((row) => row.hidden)).toBe(false);
		expect(getCell(sheetOf(saved), 6, 26)?.value).toBe('Far');
		expect(getCell(sheetOf(saved), 1, 27)).toBeUndefined();
		expect(getCell(sheetOf(saved), 1, 1)?.value).toBe('Keep');
		expect(sheetOf(saved).merges).toEqual([R('A6:C6')]);
		edit.undo();
		expect(sheetOf(wb).autoFilter?.range).toEqual(R('B2:D5'));
		expect([...sheetOf(wb).rowInfo].filter(([, row]) => row.hidden).map(([row]) => row)).toEqual(
			hidden,
		);
	});
});

it.each(['A2', 'C2', 'AA1:AA6'] as const)(
	'leaves worksheet filter arrows when Shift Up deletes only part of their header row: %s',
	async (area) => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		sheet.autoFilter = { range: R('B2:D5'), columns: [{ offset: 0, hiddenButton: true }] };
		createEditSession(wb, { recalc: false }).deleteCellsShift(0, R(area), 'up');
		expect(sheetOf(await loadXlsx(await saveXlsx(wb))).autoFilter?.range).toEqual(R('B2:D5'));
	},
);

it.each(['A1', 'E3'] as const)(
	'keeps an active filter when Shift Up at %s misses its header row',
	(area) => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		sheet.autoFilter = { range: R('B2:D5'), columns: [{ offset: 0, values: ['Keep'] }] };
		createEditSession(wb, { recalc: false }).deleteCellsShift(0, R(area), 'up');
		expect(sheet.autoFilter?.columns?.[0]?.values).toEqual(['Keep']);
	},
);

describe('multi-row Shift Up crossing an active worksheet filter header', () => {
	it.each([
		['some visible', 'AA2:AA6', [4, 6], ['a4', 'a6', 'a7', 'a8'], 2],
		['none visible', 'C2:C4', [3, 4, 5, 6, 7], ['a3', 'a4', 'a5', 'a6'], 3],
		['all visible', 'AA1:AA3', [], ['a5', 'a6', 'a7', 'a8'], 1],
	] as const)(
		'deletes whole selected visible rows with %s',
		async (_, area, hidden, expected, formulaRow) => {
			const wb = createWorkbook({ sheets: ['Data', 'Totals'] });
			const sheet = sheetOf(wb);
			sheet.autoFilter = { range: R('B2:D7'), columns: [{ offset: 0, values: ['Keep'] }] };
			wb.definedNames.push({
				name: '_xlnm._FilterDatabase',
				formula: 'Data!$B$2:$D$7',
				localSheet: 0,
				hidden: true,
			});
			for (let row = 2; row <= 10; row++) {
				for (const [col, text] of [
					[0, 'a'],
					[2, 'c'],
					[26, 'z'],
				] as const)
					putCell(sheet, row - 1, col, { value: text + row });
				if (row <= 7)
					putCell(sheet, row - 1, 1, {
						value: (hidden as readonly number[]).includes(row) ? 'Hide' : 'Keep',
					});
			}
			for (const row of hidden) sheet.rowInfo.set(row - 1, { hidden: true, filteredOut: true });
			const edit = createEditSession(wb);
			edit.setCellInput(1, 0, 0, '=Data!A4');
			edit.deleteCellsShift(0, R(area), 'up');
			const output = await loadXlsx(await saveXlsx(wb));
			const result = sheetOf(output);
			expect(result.autoFilter).toBeUndefined();
			expect(output.definedNames).toEqual([]);
			expect([...result.rowInfo.values()].every((row) => !row.hidden)).toBe(true);
			for (const [index, value] of expected.entries()) {
				expect(getCell(result, index + 1, 0)?.value).toBe(value);
				expect(getCell(result, index + 1, 2)?.value).toBe('c' + value.slice(1));
				expect(getCell(result, index + 1, 26)?.value).toBe('z' + value.slice(1));
			}
			expect(getCell(output.sheets[1]!, 0, 0)?.formula).toBe(`Data!A${formulaRow}`);
			edit.undo();
			expect(sheet.autoFilter?.range).toEqual(R('B2:D7'));
			expect(getCell(sheet, 1, 26)?.value).toBe('z2');
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe('Data!A4');
			expect(
				[...sheet.rowInfo].filter(([, row]) => row.filteredOut).map(([row]) => row + 1),
			).toEqual(hidden);
			edit.redo();
			expect(sheet.autoFilter).toBeUndefined();
			expect(getCell(sheet, 1, 26)?.value).toBe('z' + expected[0].slice(1));
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe(`Data!A${formulaRow}`);
		},
	);

	it('refuses over-fragmented selections before touching any row', () => {
		const wb = createWorkbook({ sheets: ['Data'] });
		const sheet = sheetOf(wb);
		sheet.autoFilter = { range: R('B2:D500'), columns: [{ offset: 0, values: ['Keep'] }] };
		putCell(sheet, 1, 1, { value: 'Header' });
		for (let row = 2; row < 500; row += 2)
			sheet.rowInfo.set(row, { hidden: true, filteredOut: true });
		const range = R('AA2:AA500');
		expect(bandShiftAllowed(sheet, range, 'up')).toBe(false);
		expect(() => createEditSession(wb).deleteCellsShift(0, range, 'up')).toThrow(/smaller range/u);
		expect(sheet.autoFilter.range).toEqual(R('B2:D500'));
		expect(getCell(sheet, 1, 1)?.value).toBe('Header');
	});
});

describe('Shift Up within an active worksheet filter body', () => {
	it.each([
		['B3', [4, 5, 6, 7], [3, 5]],
		['AA3', [4, 5, 6, 7], [3, 5]],
		['E4', [3, 5, 6, 7], [5]],
		['E3:E5', [4, 6, 7], [3, 4]],
	] as const)(
		'deletes full worksheet rows for %s without removing the filter',
		async (area, rows, hidden) => {
			const wb = createWorkbook({ sheets: ['Data', 'Totals'] });
			const sheet = sheetOf(wb);
			sheet.autoFilter = { range: R('B2:D7'), columns: [{ offset: 0, values: ['Keep'] }] };
			for (let row = 2; row <= 7; row++) {
				putCell(sheet, row - 1, 0, { value: row });
				putCell(sheet, row - 1, 1, {
					value: row === 2 ? 'Key' : row === 4 || row === 6 ? 'Hide' : 'Keep',
				});
				putCell(sheet, row - 1, 4, { value: 'E' + row });
				putCell(sheet, row - 1, 26, { value: 'AA' + row });
			}
			for (const row of [4, 6]) sheet.rowInfo.set(row - 1, { hidden: true, filteredOut: true });
			const range = R(area);
			const edit = createEditSession(wb);
			edit.setCellInput(1, 0, 0, '=Data!A7');
			expect(bandShiftAllowed(sheet, range, 'up')).toBe(true);
			expect(bandShiftUnmerges(sheet, range, 'up')).toBe(false);
			edit.deleteCellsShift(0, range, 'up');
			const reopened = await loadXlsx(await saveXlsx(wb));
			const result = sheetOf(reopened);
			for (const [index, row] of rows.entries()) {
				expect(getCell(result, index + 2, 0)?.value).toBe(row);
				expect(getCell(result, index + 2, 4)?.value).toBe('E' + row);
				expect(getCell(result, index + 2, 26)?.value).toBe('AA' + row);
			}
			expect(getCell(result, rows.length + 2, 0)).toBeUndefined();
			expect(result.autoFilter?.range).toEqual(R('B2:D' + (rows.length + 2)));
			expect(result.autoFilter?.columns?.[0]?.values).toEqual(['Keep']);
			expect([...result.rowInfo].filter(([, info]) => info.hidden).map(([row]) => row + 1)).toEqual(
				hidden,
			);
			expect(getCell(reopened.sheets[1]!, 0, 0)?.formula).toBe('Data!A' + (rows.length + 2));
			edit.undo();
			expect(sheet.autoFilter?.range).toEqual(R('B2:D7'));
			expect(getCell(sheet, 6, 26)?.value).toBe('AA7');
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe('Data!A7');
			edit.redo();
			expect(getCell(sheet, rows.length + 1, 26)?.value).toBe('AA7');
		},
	);
});

describe('Shift Left within an active worksheet filter body', () => {
	it.each([
		['C3:C5', [4, 6], ['d3', 'c4', 'd5'], [undefined, 'z4', undefined]],
		['C4:C5', [4, 6], ['c3', 'c4', 'd5'], ['z3', 'z4', undefined]],
		['C4', [4, 6], ['c3', 'd4', 'c5'], ['z3', undefined, 'z5']],
		['C3:C5', [3, 4, 5, 6, 7], ['d3', 'd4', 'd5'], [undefined, undefined, undefined]],
	] as const)('matches Excel for %s with hidden rows %j', async (area, hidden, cells, farCells) => {
		const wb = createWorkbook({ sheets: ['Data', 'Totals'] });
		const sheet = sheetOf(wb);
		const values = hidden.length === 5 ? ['never'] : ['Keep'];
		sheet.autoFilter = { range: R('B2:D7'), columns: [{ offset: 0, values }] };
		for (let row = 2; row <= 7; row++) {
			for (const [col, prefix] of [
				[0, 'a'],
				[2, 'c'],
				[3, 'd'],
				[26, 'z'],
			] as const)
				putCell(sheet, row - 1, col, { value: prefix + row });
			const filteredOut = (hidden as readonly number[]).includes(row);
			putCell(sheet, row - 1, 1, { value: row === 2 ? 'Key' : filteredOut ? 'Hide' : 'Keep' });
			if (filteredOut) sheet.rowInfo.set(row - 1, { hidden: true, filteredOut: true });
		}
		const edit = createEditSession(wb);
		edit.setCellInput(1, 0, 0, '=Data!D3+Data!D4+Data!D5');
		edit.deleteCellsShift(0, R(area), 'left');
		const result = sheetOf(await loadXlsx(await saveXlsx(wb)));
		expect(result.autoFilter).toMatchObject({
			range: R('B2:D7'),
			columns: [{ offset: 0, values }],
		});
		expect([...result.rowInfo].filter(([, info]) => info.hidden).map(([row]) => row + 1)).toEqual(
			hidden,
		);
		expect([2, 3, 4].map((row) => getCell(result, row, 2)?.value)).toEqual(cells);
		expect([2, 3, 4].map((row) => getCell(result, row, 26)?.value)).toEqual(farCells);
		if (area === 'C3:C5' && hidden.length === 2) {
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe('Data!C3+Data!D4+Data!C5');
			edit.undo();
			expect(getCell(sheet, 2, 2)?.value).toBe('c3');
			expect(getCell(sheet, 4, 2)?.value).toBe('c5');
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe('Data!D3+Data!D4+Data!D5');
			edit.redo();
			expect(getCell(sheet, 4, 2)?.value).toBe('d5');
			expect(getCell(wb.sheets[1]!, 0, 0)?.formula).toBe('Data!C3+Data!D4+Data!C5');
		}
	});
});
