import { describe, expect, it } from 'vitest';
import { errorsOf, runInBook, type TestBookOptions } from './test-book';

const list: TestBookOptions['seed'] = (session) => {
	session.setRangeValues(0, { row: 0, col: 0 }, [
		['Name', 'Count'],
		['pear', 3],
		['apple', 20],
		['fig', 1],
		['kiwi', 7],
	]);
};
const names = (value: (row: number, col: number) => unknown) =>
	[0, 1, 2, 3, 4].map((row) => value(row, 0));

describe('sorting', () => {
	it('sorts with Range.Sort, whose header is xlNo unless told', async () => {
		const { result, value, session } = await runInBook(
			'Range("A1:B5").Sort Key1:=Range("B1"), Order1:=xlDescending, Header:=xlYes',
			{ seed: list },
		);
		expect(result).toMatchObject({ ok: true });
		expect(names(value)).toEqual(['Name', 'apple', 'kiwi', 'pear', 'fig']);
		session.undo();
		expect(names(value)).toEqual(['Name', 'pear', 'apple', 'fig', 'kiwi']);
		const plain = await runInBook('Range("A1:B5").Sort Range("A1")', { seed: list });
		expect(names(plain.value)).toEqual(['apple', 'fig', 'kiwi', 'Name', 'pear']);
	});

	it('sorts with the Sort object as the recorder writes it', async () => {
		const { result, value, lines } = await runInBook(
			`ActiveSheet.Sort.SortFields.Clear
ActiveSheet.Sort.SortFields.Add2 Key:=Range("A2:A5"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
With ActiveSheet.Sort
.SetRange Range("A1:B5")
.Header = xlYes
.MatchCase = False
.Orientation = xlTopToBottom
.SortMethod = xlPinYin
.Apply
End With
Debug.Print ActiveSheet.Sort.SortFields.Count & " " & ActiveSheet.Sort.SortFields(1).Key.Address`,
			{ seed: list },
		);
		expect(result).toMatchObject({ ok: true });
		expect(names(value)).toEqual(['Name', 'apple', 'fig', 'kiwi', 'pear']);
		expect(lines).toEqual(['1 $A$2:$A$5']);
	});

	it('sorts whole columns from row 1, where blank cells are no labels', async () => {
		const run = (row: number) =>
			runInBook('Columns("A").Sort Key1:=Range("A1"), Header:=xlYes', {
				seed: (session) =>
					session.setRangeValues(0, { row, col: 0 }, [['title'], ['pear'], ['fig']]),
			});
		const top = await run(0);
		expect(top.result).toMatchObject({ ok: true });
		expect(names(top.value)).toEqual(['title', 'fig', 'pear', null, null]);
		expect(names((await run(1)).value)).toEqual(['fig', 'pear', 'title', null, null]);
	});

	it('refuses a sort without a key, outside its keys, or beyond this editor', async () => {
		expect(
			await errorsOf(
				[
					'Range("A1:B5").Sort',
					'Range("A1:B5").Sort Range("D1")',
					'Range("A1:B5").Sort Range("A1"), 3',
					'ActiveSheet.Sort.Apply',
					'ActiveSheet.Sort.SortFields.Add Range("A1"), xlSortOnCellColor',
					'Range("A1:B5").Sort Range("A1"), OrderCustom:=2',
				],
				{ seed: list },
			),
		).toEqual([1004, 1004, 1004, 1004, 445, 445]);
	});
});

describe('Range.AutoFilter', () => {
	const hidden = (sheet: { rowInfo: ReadonlyMap<number, { filteredOut?: boolean }> }) =>
		[...sheet.rowInfo].filter(([, info]) => info.filteredOut).map(([row]) => row);

	it('turns the filter on, filters, shows all and turns it off again', async () => {
		const { result, lines, ws } = await runInBook(
			`Range("A1").AutoFilter
Debug.Print ActiveSheet.AutoFilterMode & " " & ActiveSheet.FilterMode & " " & ActiveSheet.AutoFilter.Range.Address
Range("A1:B5").AutoFilter Field:=2, Criteria1:=">2", Operator:=xlAnd, Criteria2:="<10"
Debug.Print ActiveSheet.FilterMode
ActiveSheet.ShowAllData
Debug.Print ActiveSheet.FilterMode
Range("A1").AutoFilter
Debug.Print ActiveSheet.AutoFilterMode & " " & (ActiveSheet.AutoFilter Is Nothing)
Range("A1:B5").AutoFilter 1, Array("fig", "pear"), xlFilterValues`,
			{ seed: list },
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['True False $A$1:$B$5', 'True', 'False', 'False True']);
		expect(hidden(ws)).toEqual([2, 4]);
	});

	it('changes no filter of a protected sheet, except turning it off where that is allowed', async () => {
		const statements = [
			'Range("A1:B5").AutoFilter 1, "fig"',
			'Range("A1:B5").AutoFilter',
			'ActiveSheet.ShowAllData',
			'ActiveSheet.AutoFilterMode = False',
		];
		const protect = (allow: string[]): TestBookOptions => ({
			seed(session) {
				list!(session);
				session.setAutoFilter(0, { start: { row: 0, col: 0 }, end: { row: 4, col: 1 } });
				session.workbook.sheets[0]!.protection = { sheet: true, allow };
			},
		});
		expect(await errorsOf(statements, protect(['autoFilter']))).toEqual([1004, 1004, 1004, 0]);
		expect(await errorsOf(statements, protect([]))).toEqual([1004, 1004, 1004, 1004]);
	});

	it('refuses fields outside the list and what it does not have, by name', async () => {
		expect(
			await errorsOf(
				[
					'Range("A1:B5").AutoFilter 3, "x"',
					'Range("A1:B5").AutoFilter 0, "x"',
					'ActiveSheet.AutoFilterMode = True',
					'ActiveSheet.ShowAllData',
					'Range("A1:B5").AutoFilter 1, 1, xlFilterIcon',
				],
				{ seed: list },
			),
		).toEqual([1004, 1004, 1004, 1004, 445]);
	});
});
