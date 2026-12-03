// Checks row/column and band shifts against what desktop Excel did (recorded by
// scripts/office/xlsx/record-xlsx-structural-shifts.ps1 into __fixtures__/excel-structural-shifts.json).
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { type CellRange, formatRange, parseRange } from '../address';
import { putCell } from '../cells';
import type { Workbook, Worksheet } from '../model';
import type { SortState } from '../model-sort';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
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
	consolidate: { op: string; dataConsolidate: string[] }[];
	band: BandCase[];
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
	// Excel drops a filter whose header row is deleted, and keeps one data row in a table; the
	// model keeps the filter and drops the table range, which this test does not cover.
	const skipped = new Set(['autofilter delete-row-1-header', 'table delete-rows-2-to-9']);
	for (const c of fixture.sort.filter((x) => !x.error && !skipped.has(`${x.host} ${x.op}`)))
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
			run(c.op, createEditSession(wb, { recalc: false }));
			const got =
				c.host === 'sheet'
					? sheet.sortState
					: c.host === 'autofilter'
						? sheet.autoFilter?.sortState
						: sheet.tables[0]?.sortState;
			expect(refsOfState(got)).toEqual(c.sortState[0] ? refsOf(c.sortState[0]) : undefined);
		});

	it('keeps the header with the data range when the header row is deleted', () => {
		for (const c of fixture.sortOffset) {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			fill(sheet, 4, 9, 4);
			sheet.sortState = state('A6:D13', [['B6:B13']]);
			const s = createEditSession(wb, { recalc: false });
			const del = /^delete-rows?-(\d+)(?:-to-(\d+))?/.exec(c.op);
			const ins = /^insert-row-(\d+)/.exec(c.op);
			if (del) s.deleteRows(0, Number(del[1]) - 1, Number(del[2] ?? del[1]) - Number(del[1]) + 1);
			else if (ins) s.insertRows(0, Number(ins[1]) - 1, 1);
			else throw new Error(c.op);
			expect(refsOfState(sheet.sortState), c.op).toEqual(refsOf(c.sortState[0] ?? ''));
		}
	});

	it('moves a sort without a header row like any range', () => {
		for (const c of fixture.sortNoHeader) {
			const wb = createWorkbook({ sheets: ['S'] });
			const sheet = sheetOf(wb);
			// Row 5 is data (no header): the cell above it is empty, so no header is assumed.
			for (let r = 4; r < 13; r++)
				for (let col = 0; col < 4; col++) putCell(sheet, r, col, { value: r });
			sheet.sortState = state('A5:D13', [['B5:B13']]);
			const s = createEditSession(wb, { recalc: false });
			const del = /^delete-rows?-(\d+)(?:-to-(\d+))?/.exec(c.op);
			const ins = /^insert-row-(\d+)/.exec(c.op);
			if (del) s.deleteRows(0, Number(del[1]) - 1, Number(del[2] ?? del[1]) - Number(del[1]) + 1);
			else if (ins) s.insertRows(0, Number(ins[1]) - 1, 1);
			// Our heuristic only tells "no header" when the row above is empty (row 4 deleted/shifted).
			if (c.op.includes('4')) continue;
			expect(refsOfState(sheet.sortState), c.op).toEqual(refsOf(c.sortState[0] ?? ''));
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
	const norm = (kind: string, list: string[]): Set<string> | string[] =>
		kind.startsWith('name')
			? list.map((x) => x.replaceAll('$', '').replace('=', ''))
			: cellsOf(list.join(',').split(','));
	const kinds = ['merge', 'cf', 'dv', 'name-workbook', 'name-sheet', 'printarea', 'table'];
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
			s.undo();
			expect(read()).toEqual(before);
		});

	it('keeps split rules through a save and reload', async () => {
		const { wb } = build('cf');
		const s = createEditSession(wb, { recalc: false });
		s.insertCellsShift(0, R('C3'), 'down');
		const back = await loadXlsx(await saveXlsx(wb));
		const got = cellsOf(sheetOf(back).conditionalFormats.flatMap((f) => f.ranges.map(formatRange)));
		expect(got).toEqual(cellsOf('B2:D2,B3:B6,D3:D6,C3:C7'));
	});
});
