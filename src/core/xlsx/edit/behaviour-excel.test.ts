import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { getCell } from '../cells';
import { applyTint } from '../layout/tint';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';

// What Excel 16 (build 20625) does, recorded by scripts/office/xlsx/record-xlsx-view-behaviour.ps1:
// the workbook has one sheet per sort and filter Excel applied, the JSON the order of the IDs in
// the first column (or row), the IDs a filter leaves, the panes and the colours.
const file = (name: string) => readFileSync(new URL(`../__fixtures__/${name}`, import.meta.url));
interface Pane {
	range?: string;
	splitRow: number;
	splitColumn: number;
}
const recorded = JSON.parse(file('excel-view-behaviour.json').toString('utf8')) as {
	freeze: Record<string, Pane>;
	sort: Record<string, number[]>;
	filter: Record<string, number[]>;
	tint: [theme: number, tint: number, rgb: string][];
};
const load = () => loadXlsx(new Uint8Array(file('excel-view-behaviour.xlsx')));
const indexOf = (wb: Workbook, name: string) => wb.sheets.findIndex((sheet) => sheet.name === name);

describe('sorts against Excel 16', () => {
	// "Sort text as numbers" is a choice of the moment: a file does not hold it.
	const names = Object.keys(recorded.sort).filter((name) => !name.includes('numbers'));

	it.each(names)('%s', async (name) => {
		const wb = await load();
		const s = indexOf(wb, name);
		const sheet = wb.sheets[s]!;
		const want = recorded.sort[name]!;
		const across = name.startsWith('across-');
		const ids = () =>
			want.map((_v, i) => getCell(sheet, across ? 0 : i, across ? i : 0)?.value as number);
		expect(ids()).toEqual(want);
		// Back in the order of the IDs with everything shown, then Data > Reapply on the saved sort.
		const saved = structuredClone(sheet.sortState)!;
		const columns = structuredClone(sheet.columns);
		const rowInfo = structuredClone(sheet.rowInfo);
		for (const info of [...sheet.columns, ...sheet.rowInfo.values()]) delete info.hidden;
		const session = createEditSession(wb, { recalc: false });
		session.sort(s, saved.range, [{ col: 0 }], false, across ? { leftToRight: true } : undefined);
		expect(ids()).toEqual([...want].sort((a, b) => a - b));
		sheet.columns = columns;
		for (const [row, info] of rowInfo) sheet.rowInfo.set(row, info);
		sheet.sortState = saved;
		session.reapplyFilter(s);
		expect(ids()).toEqual(want);
	});
});

describe('filter criteria against Excel 16', () => {
	it.each(Object.keys(recorded.filter))('%s', async (name) => {
		const wb = await load();
		const s = indexOf(wb, `filter-${name}`);
		const sheet = wb.sheets[s]!;
		const { range } = sheet.autoFilter!;
		const shown = () =>
			Array.from({ length: range.end.row }, (_v, i) => i + 1).filter(
				(row) => !sheet.rowInfo.get(row)?.hidden,
			);
		expect(shown()).toEqual(recorded.filter[name]);
		for (const info of sheet.rowInfo.values()) delete info.hidden;
		createEditSession(wb, { recalc: false }).reapplyFilter(s);
		expect(shown()).toEqual(recorded.filter[name]);
	});
});

describe('frozen panes against Excel 16', () => {
	const edits = Object.entries(recorded.freeze).filter(([, pane]) => pane.range);

	it.each(edits)('%s', (name, { range, splitRow, splitColumn }) => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		const start = name.startsWith('home') ? undefined : { row: 49, col: 3 };
		session.setFreeze(
			0,
			start ? { rows: 5, cols: 2, start } : { rows: 3, cols: name.includes('rows') ? 0 : 2 },
		);
		const [first = '', last = ''] = range!.split(':');
		const rows = /^\d/.test(first);
		const span = parseRange(rows ? `A${first}:A${last}` : `${first}1:${last}1`)!;
		const at = rows ? span.start.row : span.start.col;
		const count = (rows ? span.end.row : span.end.col) - at + 1;
		const insert = rows ? session.insertRows : session.insertColumns;
		const remove = rows ? session.deleteRows : session.deleteColumns;
		(name.includes('insert') ? insert : remove)(0, at, count);
		expect(wb.sheets[0]!.view.freeze).toEqual({
			rows: splitRow,
			cols: splitColumn,
			...(start ? { start } : {}),
		});
	});
});

it('gives a tinted theme colour the RGB Excel 16 gives it', () => {
	const base = new Map(
		recorded.tint.filter(([, tint]) => !tint).map(([theme, , rgb]) => [theme, rgb]),
	);
	for (const [theme, tint, rgb] of recorded.tint)
		expect(applyTint(base.get(theme)!, tint), `${theme} ${tint}`).toBe(`#${rgb}`);
	expect(recorded.tint).toHaveLength(240);
});
