import { describe, expect, it } from 'vitest';
import { createEditSession } from '../../xlsx/edit/session';
import type { CellValue } from '../../xlsx/model';
import { createWorkbook } from '../../xlsx/workbook';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, evaluate = true) {
	const session = createEditSession(createWorkbook(), { recalc: false });
	const cells: CellValue[][] = [
		[1.5, 'abc'],
		[2.5, 'x'],
		[10, 'y'],
	];
	const objects = new VbaHostObjects();
	let calls = 0;
	const bindings = excelVbaHost({
		name: () => 'Book.xlsm',
		activeSheet: () => 0,
		readOnly: () => false,
		...(evaluate
			? {
					evaluate: (formula: string) => {
						calls++;
						return session.calc.evaluate(formula, { sheet: 0, row: 0, col: 0 });
					},
				}
			: {}),
		sheets: () => [
			{
				name: 'Data',
				read: (row, col) => cells[row]?.[col] ?? null,
				write: () => {
					throw new Error('No content edits');
				},
			},
		],
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		await runner.load({
			...bindings,
			modules: [
				{
					name: 'Main',
					kind: 'standard',
					source: 'Option Explicit\nSub Edit()\n' + body + '\nEnd Sub',
				},
			],
		});
		return { result: await runner.run('Edit'), lines, calls: () => calls };
	} finally {
		runner.dispose();
	}
}

describe('WorksheetFunction through the formula engine', () => {
	it('evaluates common functions with the engine and keeps cell and array arguments', async () => {
		const { result, lines } = await run(`With WorksheetFunction
 Debug.Print .Round(2.345, 2)
 Debug.Print .RoundUp(Range("A1"), 0)
 Debug.Print .Large(Range("A1:A3"), 2)
 Debug.Print .Percentile_Inc(Range("A1:A3"), 0.5)
 Debug.Print .SumProduct(Array(1, 2, 3), Array(4, 5, 6))
 Debug.Print .Text(1234.5, "#,##0.00")
 Debug.Print .Substitute("a""b", """", "-")
 Debug.Print .Proper("hello world")
 Debug.Print .Pi()
 Debug.Print .Mod(10, 3) & .Gcd(12, 18)
 Debug.Print .TextJoin(",", True, Range("B1:B3"))
 Debug.Print .IfError(1, 2)
 Debug.Print .Ceiling_Math(2.1)
 Debug.Print TypeName(.Round(2.5, 0))
End With
Debug.Print Application.Round(1.005, 2)`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual([
			'2.35',
			'2',
			'2.5',
			'2.5',
			'32',
			'1,234.50',
			'a-b',
			'Hello World',
			'3.14159265358979',
			'16',
			'abc,x,y',
			'1',
			'3',
			'Double',
			'1.01',
		]);
	});

	it('raises error 1004 from WorksheetFunction and returns the error value from Application', async () => {
		const { result, lines } = await run(`Debug.Print IsError(Application.Sqrt(-1))
Debug.Print CStr(Application.Sqrt(-1))
Debug.Print WorksheetFunction.Sqrt(-1)`);
		expect(lines).toEqual(['True', 'Error 2036']);
		expect(result).toMatchObject({ ok: false, error: { number: 1004 } });
	});

	it('raises error 438 without a host evaluator and for functions it does not offer', async () => {
		expect((await run('Debug.Print WorksheetFunction.Round(1.5, 0)', false)).result).toMatchObject({
			ok: false,
			error: { number: 438 },
		});
		expect((await run('Debug.Print WorksheetFunction.Indirect("A1")')).result).toMatchObject({
			ok: false,
			error: { number: 438 },
		});
	});

	it.each([
		'Debug.Print WorksheetFunction.SumProduct(Range("A1:A4097"))',
		'Debug.Print WorksheetFunction.Round(Null, 1)',
		'Debug.Print WorksheetFunction.Round(Range("A1:A4097"), 1)',
		'Debug.Print WorksheetFunction.Concat(String(900000, "a"), String(200000, "b"))',
	])('bounds the arguments of %s before evaluating', async (body) => {
		const { result, calls } = await run(body);
		expect(result).toMatchObject({ ok: false });
		expect(calls()).toBe(0);
	});
});
