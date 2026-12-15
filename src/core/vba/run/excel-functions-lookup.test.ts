import { expect, it } from 'vitest';
import { cellError, type CellValue } from '../../xlsx/model';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

// A1:D5 and the WorksheetFunction expectations below were compared with
// Excel 16.0 build 20625 in a blank workbook, via its public object model.
async function probes(cases: readonly string[], readOnly = false) {
	const cells: CellValue[][] = [
		[1, 'Red', 10, 5],
		[2, 'Blue', 20, 4],
		[2, 'Red', 30, 3],
		[4, 'Red', 40, 2],
		[5, 'red*', 50, 1],
	];
	const objects = new VbaHostObjects();
	const bindings = excelVbaHost({
		name: () => 'Lookup.xlsm',
		activeSheet: () => 0,
		readOnly: () => readOnly,
		sheets: () => [
			{
				name: 'Data',
				read: (row, col) => (col === 5 ? cellError('#DIV/0!') : (cells[row]?.[col] ?? null)),
				write: ({ start }, values) => {
					cells[start.row]![start.col] = values[0]![0]!;
				},
			},
		],
	})(objects);
	const runner = new VbaRunner({ start: channel, objects });
	const source =
		cases
			.map((expr, i) =>
				[
					'Function Probe' + i + '()',
					'Dim f As WorksheetFunction',
					'Set f = Application.WorksheetFunction',
					'Probe' + i + ' = ' + expr,
					'End Function',
				].join('\r\n'),
			)
			.join('\r\n') +
		'\r\n' +
		`
Function EditIndex()
    Dim cell As Range
    Set cell = WorksheetFunction.Index(Range("A1:C5"), 2, 2)
    cell.Value = "Green"
    EditIndex = Range("B2").Value
End Function`;
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [{ name: 'Tools', kind: 'standard', source }],
		});
		expect(loaded.diagnostics).toEqual([]);
		const results = [];
		for (const i of cases.keys()) {
			const result = await runner.run('Probe' + i);
			results.push(result.ok ? result.value : result.error?.number);
		}
		return results;
	} finally {
		runner.dispose();
	}
}

const num = (v: number) => ({ t: 'double', v });
const text = (v: string) => ({ t: 'string', v });
const error = (v: number) => ({ t: 'error', v });
const row = (...items: unknown[]) => ({ t: 'array', bounds: [[1, items.length]], items });
const col = (...items: unknown[]) => ({
	t: 'array',
	bounds: [
		[1, items.length],
		[1, 1],
	],
	items,
});

it('uses Excel exact, wildcard and approximate lookup rules with ranges, arrays and named arguments', async () => {
	expect(
		await probes([
			'f.Match(2, Range("A1:A5"), 0)',
			'f.Match(2, Range("A1:A5"))',
			'f.Match(3.5, Range("D1:D5"), -1)',
			'f.Match("r*", Range("B1:B5"), 0)',
			'f.Match(2, Array(1, 2, 3), 0)',
			'f.Match(Arg3:=0, Arg2:=Range("A1:A5"), Arg1:=Range("A2"))',
			'f.VLookup(2, Range("A1:C5"), 3, False)',
			'Application.VLookup(2, Range("A1:C5").Value2, 3)',
			'f.VLookup(2, Range("A1:C5"), 2.9, False)',
			'f.HLookup("RED", Range("A1:C5"), 2, False)',
			'f.HLookup(5, Range("A1:D5"), 2, True)',
			'f.VLookup(Range("A1:A2"),Range("A1:C5"),3,False)',
			'f.Match(Array(1, 2, 9),Range("A1:A5"),0)',
			'f.VLookup(2,Range("A1:E5"),5,False)',
		]),
	).toEqual([
		num(2),
		num(3),
		num(2),
		num(1),
		num(2),
		num(2),
		num(20),
		num(30),
		text('Blue'),
		text('Blue'),
		num(2),
		col(num(10), num(20)),
		row(num(1), num(2), error(2042)),
		{ t: 'empty' },
	]);
});

it('returns live INDEX references, guarded edits and 1-based array slices', async () => {
	expect(
		await probes([
			'f.Index(Range("A1:C5"),2,2).Address',
			'Application.Index(Range("A1:C5"),2,0).Address',
			'f.Index(Range("A1:C5"),0,2).Address',
			'f.Index(Range("A1:C5"),0,0).Address',
			'f.Index(Range("A1:A5,C1:C5"),2,1,2).Address',
			'f.Index(Range("A1:C1"),2).Value',
			'f.Index(Range("A1:A5"),2)',
			'f.Index(Range("A1:C5").Value2,2,2)',
			'f.Index(Range("A1:C5").Value2,2)',
			'f.Index(Range("A1:C5").Value2,0,2)',
			'f.Index(Array("a","b"),2)',
			'EditIndex',
		]),
	).toEqual([
		text('$B$2'),
		text('$A$2:$C$2'),
		text('$B$1:$B$5'),
		text('$A$1:$C$5'),
		text('$C$2'),
		text('Red'),
		num(2),
		text('Blue'),
		row(num(2), text('Blue'), num(20)),
		col(text('Red'), text('Blue'), text('Red'), text('Red'), text('red*')),
		text('b'),
		text('Green'),
	]);
	expect(await probes(['EditIndex'], true)).toEqual([1004]);
});

it('applies SUMIF and COUNTIF criteria to local ranges without evaluating strings as formulas', async () => {
	expect(
		await probes([
			'f.CountIf(Range("B1:B5"),"red")',
			'f.CountIf(Range("B1:B5"),"red~*")',
			'f.CountIfs(Range("B1:B5"),"r*",Range("C1:C5"),">20")',
			'Application.SumIf(Range("A1:A5"),">=2")',
			'f.SumIf(Range("B1:B5"),"r*",Range("C1"))',
			'f.SumIfs(Range("C1:C5"),Range("B1:B5"),"r*",Range("A1:A5"),"<4")',
			'f.SumIfs(Range("C1:C5"),Range("B1:B5"),"r*",Range("A1:A5"),"<4",Range("D1:D5"),">3")',
			'f.CountIf(Arg2:=Range("B1"),Arg1:=Range("B1:B5"))',
			'f.CountIf(Range("B1:B5"),Array("red","blue"))',
			'f.SumIf(Range("B1:B5"),Array("red","blue"),Range("C1:C5"))',
			'Application.CountIf(Range("E1:E5"),"")',
			'f.CountIf(Range("B1:B5"),"=SUM(A1:A2)")',
			'f.CountIfs(Range("B1:B5"),"r*",Range("A1:A5"))',
		]),
	).toEqual([
		num(3),
		num(1),
		num(3),
		num(13),
		num(130),
		num(40),
		num(10),
		num(3),
		row(num(3), num(1)),
		row(num(80), num(20)),
		num(5),
		num(0),
		num(4),
	]);
});

it('preserves WorksheetFunction exceptions and Application error values', async () => {
	expect(
		await probes([
			'f.Match(9, Range("A1:A5"),0)',
			'Application.Match(9,Range("A1:A5"),0)',
			'Application.Match(2,Range("A1:C5"),0)',
			'Application.VLookup(1,Range("A1:C5"),0,False)',
			'Application.VLookup(1,Range("A1:C5"),4,False)',
			'f.VLookup(1,Range("A1:F5"),6,False)',
			'Application.Index(Range("A1:C5"),2)',
			'f.Index(Range("A1:A5"),6,1)',
			'Application.Index(Range("A1:A5"),2,1,2)',
			'Application.SumIfs(Range("C1:C5"),Range("B1:B2"),"red")',
			'f.CountIfs(Range("B1:B5"),"red",Range("A1:A2"),2)',
			'f.CountIf(Range("A1:A2,C3:C4"),">1")',
			'Application.SumIf(Range("B1:B5"),"Red",Range("F1"))',
			'Application.SumIf(Range("B1:B5"),"none",Range("F1"))',
		]),
	).toEqual([
		1004,
		error(2042),
		error(2042),
		error(2015),
		error(2023),
		1004,
		error(2023),
		1004,
		error(2023),
		error(2015),
		1004,
		1004,
		error(2007),
		num(0),
	]);
});

it('bounds reads across arguments, resized ranges and repeated array scans', async () => {
	expect(
		await probes([
			'Application.Match(1,Range("A:A"),0)',
			'Application.VLookup(1,Range("A1:C2000"),2)',
			'Application.CountIfs(Range("A1:A3000"),1,Range("B1:B3000"),2)',
			'Application.SumIf(Range("A1:A3000"),1,Range("C1"))',
			'Application.CountIf(Range("A1:A2500"),Array(1,2))',
			'f.Index(Range("A:A"),0).Value',
			'f.Index(Range("A:A"),3).Value',
			'f.CountIf(Range("A1:A5"),String(256,"a"))',
		]),
	).toEqual([1004, 1004, 1004, 1004, 1004, 1004, num(2), 1004]);
});
