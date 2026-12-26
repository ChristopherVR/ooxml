import { describe, expect, it } from 'vitest';
import { errorsOf, runInBook, type TestBookOptions } from './test-book';

const seed: TestBookOptions['seed'] = (session) => {
	session.setCellInput(0, 0, 0, '1');
	session.setCellInput(0, 1, 0, '2');
	session.setCellInput(0, 0, 1, '=A1*10');
	session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
		numFmt: '0.00',
		font: { bold: true },
	});
};

describe('Range.Copy, Cut and PasteSpecial', () => {
	it('copies to a destination with formats and moved references, in one undo step', async () => {
		const book = await runInBook('Range("A1:B1").Copy Destination:=Range("D5")', { seed });
		expect(book.result).toMatchObject({ ok: true });
		expect([book.value(4, 3), book.formula(4, 4), book.value(4, 4)]).toEqual([1, 'D5*10', 10]);
		expect(book.style(4, 3)).toMatchObject({ numFmt: '0.00', font: { bold: true } });
		book.session.undo();
		expect(book.value(4, 3)).toBeNull();
	});

	it('repeats a copied cell over a larger destination and pastes on another sheet', async () => {
		const { result, value, lines } = await runInBook(
			`Range("A1").Copy Range("C1:C3")
Range("A1:A2").Copy
Debug.Print Application.CutCopyMode
Worksheets("Data").Range("B2").PasteSpecial Paste:=xlPasteValues
Application.CutCopyMode = False
Debug.Print Application.CutCopyMode`,
			{ seed },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(0, 2), value(2, 2), value(1, 1, 1), value(2, 1, 1)]).toEqual([1, 1, 1, 2]);
		expect(lines).toEqual(['1', 'False']);
	});

	it('moves cut cells with the formulas that point at them', async () => {
		const { value, formula } = await runInBook('Range("A1").Cut Range("F9")', { seed });
		expect([value(0, 0), value(8, 5), formula(0, 1)]).toEqual([null, 1, 'F9*10']);
	});

	it('pastes values, formats, operations and a transposed block', async () => {
		const { result, value, formula, style } = await runInBook(
			`Range("A1:B1").Copy
Range("D1").PasteSpecial xlPasteValues
Range("D2").PasteSpecial xlPasteFormats
Range("D3").PasteSpecial Paste:=xlPasteValuesAndNumberFormats, Transpose:=True
Range("A2").PasteSpecial Paste:=xlPasteValues, Operation:=xlPasteSpecialOperationAdd`,
			{ seed },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(0, 4), formula(0, 4)]).toEqual([10, undefined]);
		expect(style(0, 3).font.bold).toBeFalsy();
		expect([value(1, 3), style(1, 3).font.bold]).toEqual([null, true]);
		expect([value(2, 3), value(3, 3), style(2, 3).numFmt]).toEqual([1, 10, '0.00']);
		expect(value(1, 0)).toBe(3);
	});

	it('copies whole columns with their width and never visits a million rows', async () => {
		const { result, value, lines } = await runInBook(
			`Columns("A").ColumnWidth = 20
Columns("A").Copy Columns("G")
Debug.Print Columns("G").ColumnWidth
Rows("1:2").Copy Rows(11)`,
			{ seed },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(0, 6), value(1, 6), value(10, 0)]).toEqual([1, 2, 1]);
		expect(lines).toEqual(['20']);
	});

	it('forgets what was copied when the run ends or cells move', async () => {
		expect(
			await errorsOf(
				[
					'Range("D1").PasteSpecial',
					'Range("A1").Copy',
					'Rows(1).Delete',
					'Range("D1").PasteSpecial',
				],
				{ seed },
			),
		).toEqual([1004, 0, 0, 1004]);
	});

	it('refuses wrong arguments, blocks that do not fit and what it cannot do, by name', async () => {
		const { lines } = await runInBook(
			`On Error Resume Next
Range("A1").Copy
Range("D1").PasteSpecial 99
Debug.Print Err.Number: Err.Clear
Range("D1").PasteSpecial Operation:=9
Debug.Print Err.Number: Err.Clear
Columns("A").Copy Range("C2")
Debug.Print Err.Number: Err.Clear
Range("A1,C3").Cut Range("F1")
Debug.Print Err.Number: Err.Clear
Range("A1").Cut
Range("D1").PasteSpecial xlPasteValues
Debug.Print Err.Number: Err.Clear
Range("A1:XFC400").Copy Range("A500")
Debug.Print Err.Number: Err.Clear
Columns("A").Copy
Range("D1").PasteSpecial Transpose:=True
Debug.Print Err.Number & " " & Err.Description`,
			{ seed },
		);
		expect(lines).toEqual([
			'1004',
			'1004',
			'1004',
			'1004',
			'1004',
			'1004',
			'445 Transposing whole rows or columns is not supported.',
		]);
	});

	it('pastes on a protected sheet only into unlocked cells', async () => {
		const book = await runInBook(
			`On Error Resume Next
Range("A1").Copy Range("C1")
Debug.Print Err.Number: Err.Clear
Range("A1").Copy Range("C2")
Debug.Print Err.Number: Err.Clear
Range("A1").Cut Range("C2")
Debug.Print Err.Number`,
			{
				seed(session) {
					seed!(session);
					session.applyStyle(0, [{ start: { row: 1, col: 2 }, end: { row: 1, col: 2 } }], {
						protection: { locked: false },
					});
					session.workbook.sheets[0]!.protection = { sheet: true };
				},
			},
		);
		expect(book.lines).toEqual(['1004', '0', '1004']);
		expect([book.value(0, 2), book.value(1, 2), book.value(0, 0)]).toEqual([null, 1, 1]);
	});

	it('gives the result and not the formula of a hidden cell on a protected sheet', async () => {
		const { result, value, formula } = await runInBook('Range("A1").Copy Range("C1")', {
			seed(session) {
				session.setCellInput(0, 0, 0, '=1+1');
				session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
					protection: { hidden: true },
				});
				session.applyStyle(0, [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }], {
					protection: { locked: false },
				});
				session.workbook.sheets[0]!.protection = { sheet: true };
			},
		});
		expect(result).toMatchObject({ ok: true });
		expect([value(0, 2), formula(0, 2)]).toEqual([2, undefined]);
	});

	it('bounds a repeated row even when it is empty, and ends the copy for any CutCopyMode', async () => {
		const { lines } = await runInBook(
			`On Error Resume Next
Rows(5).Copy Rows("6:1048576")
Debug.Print Err.Number
Range("A1").Copy
Application.CutCopyMode = True
Debug.Print Application.CutCopyMode`,
			{ seed },
		);
		expect(lines).toEqual(['1004', 'False']);
	});

	it('changes nothing when the editor refuses', async () => {
		expect(
			await errorsOf(
				[
					'Range("A1").Copy Range("C1")',
					'Rows(1).Delete',
					'Range("A1").HorizontalAlignment = xlCenter',
					'Worksheets.Add',
					'Range("A1:A2").Sort Range("A1")',
				],
				{ seed, refuses: true },
			),
		).toEqual([1004, 1004, 1004, 1004, 1004]);
	});
});
