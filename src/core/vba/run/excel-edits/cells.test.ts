import { describe, expect, it } from 'vitest';
import { errorsOf, runInBook, type TestBookOptions } from './test-book';

const numbers: TestBookOptions['seed'] = (session) => {
	[1, 2, 3, 4].forEach((value, row) => session.setCellValue(0, row, 0, value));
	session.setCellInput(0, 0, 2, '=A3');
};

describe('Range.Insert and Delete', () => {
	it('moves cells with the references to them, each call one undo step', async () => {
		const { result, value, formula, session } = await runInBook(
			`Rows("2:3").Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
Range("A1").Delete Shift:=xlUp`,
			{ seed: numbers },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(0, 0), value(2, 0), value(3, 0)]).toEqual([null, 2, 3]);
		expect(formula(0, 2)).toBe('A4');
		session.undo();
		session.undo();
		expect([value(0, 0), value(1, 0), formula(0, 2)]).toEqual([1, 2, 'A3']);
	});

	it('inserts copied cells while something is copied', async () => {
		const { result, value, lines } = await runInBook(
			`Rows(1).Copy
Rows(3).Insert Shift:=xlDown
Debug.Print Application.CutCopyMode`,
			{ seed: numbers },
		);
		expect(result).toMatchObject({ ok: true });
		expect([0, 1, 2, 3, 4].map((row) => value(row, 0))).toEqual([1, 2, 1, 3, 4]);
		expect(lines).toEqual(['False']);
	});

	it('refuses a wrong direction or origin and a protected sheet', async () => {
		expect(
			await errorsOf([
				'Range("A1").Insert xlUp',
				'Range("A1").Delete xlDown',
				'Range("A1").Insert xlDown, 5',
			]),
		).toEqual([1004, 1004, 1004]);
		expect(
			await errorsOf(['Range("A1").Insert', 'Rows(1).Delete', 'Rows(1).Insert'], {
				seed(session) {
					session.workbook.sheets[0]!.protection = { sheet: true, allow: ['insertRows'] };
				},
			}),
		).toEqual([1004, 1004, 0]);
	});
});

describe('Range.Delete with a filter on', () => {
	/** Ten rows, the filter of B2:D7 hiding rows 4 and 6. */
	const filtered: TestBookOptions['seed'] = (session) => {
		session.setRangeValues(
			0,
			{ row: 0, col: 0 },
			Array.from({ length: 12 }, (_v, i) => [i + 1, i === 3 || i === 5 ? 'Hide' : 'Keep', i, i, i]),
		);
		session.setAutoFilter(0, { start: { row: 1, col: 1 }, end: { row: 6, col: 3 } });
		session.filterColumn(0, 1, ['Keep']);
	};

	// Excel deletes each row once (excel-filter-shift-up-objects.json, `areas-*`).
	it.each([
		['C3,C5:C6', [1, 2, 4, 6, 7, 8, 9, 10, 11, 12]],
		['C5,E5', [1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12]],
		['C9,E3', [1, 2, 4, 5, 6, 7, 8, 10, 11, 12]],
		['A1:A10,C9,E5', [4, 6, 11, 12]],
	])('deletes the rows of %s once, as one undo step', async (areas, rows) => {
		const { result, value, session } = await runInBook(
			`Range("${areas}").Delete Shift:=xlShiftUp`,
			{ seed: filtered },
		);
		expect(result).toMatchObject({ ok: true });
		const left = () => Array.from({ length: 12 }, (_v, row) => value(row, 0)).filter(Boolean);
		expect(left()).toEqual(rows);
		session.undo();
		expect(left()).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
	});
});

describe('Range.Clear and its kin', () => {
	it('clears whole columns, content and format, in one step', async () => {
		const { result, value, ws, session } = await runInBook(
			`Columns("A").HorizontalAlignment = xlCenter
Columns("A").Clear`,
			{ seed: numbers },
		);
		expect(result).toMatchObject({ ok: true });
		expect(value(0, 0)).toBeNull();
		expect(ws.columns.find(({ min }) => min === 0)?.styleId ?? 0).toBe(0);
		session.undo();
		expect(value(3, 0)).toBe(4);
	});

	it('changes no part of a merged cell', async () => {
		expect(
			await errorsOf(['Range("A1:B2").Merge', 'Range("A1").Clear', 'Range("A1:B2").Clear']),
		).toEqual([0, 1004, 0]);
	});
});

describe('Fill and Replace', () => {
	it('fills down and beside, from the row above when one row is given', async () => {
		const { result, formula, value } = await runInBook(
			`Range("C1:C3").FillDown
Range("A5").FillDown
Range("A4:B4").FillRight`,
			{ seed: numbers },
		);
		expect(result).toMatchObject({ ok: true });
		expect([formula(1, 2), formula(2, 2)]).toEqual(['A4', 'A5']);
		expect([value(4, 0), value(3, 1)]).toEqual([4, 4]);
	});

	it('fills a series, copies and formats alone', async () => {
		const { result, value, style } = await runInBook(
			`Range("A1:A2").AutoFill Destination:=Range("A1:A6"), Type:=xlFillDefault
Range("E1").Value = 5
Range("E1").Font.Bold = True
Range("E1").AutoFill Range("E1:E3"), xlFillSeries
Range("E1").AutoFill Range("E1:G1"), xlFillCopy
Range("E1").AutoFill Range("E1:E9"), xlFillFormats`,
			{ seed: numbers },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(5, 0), value(2, 4), value(0, 6), value(8, 4)]).toEqual([6, 7, 5, null]);
		expect(style(8, 4).font.bold).toBe(true);
	});

	it('fills whole rows and columns from the edge of the sheet', async () => {
		const { result, value } = await runInBook(
			`Columns("A:C").FillRight
Rows(5).FillDown`,
			{ seed: (session) => session.setCellValue(0, 3, 0, 7) },
		);
		expect(result).toMatchObject({ ok: true });
		expect([value(3, 1), value(3, 2), value(3, 3), value(4, 2)]).toEqual([7, 7, null, 7]);
		// Row 1 is blank, and so is the last row of the sheet.
		const blank: TestBookOptions['seed'] = (session) => session.setCellValue(0, 3, 0, 7);
		expect((await runInBook('Columns("A").FillDown', { seed: blank })).value(3, 0)).toBeNull();
		expect((await runInBook('Columns("A").FillUp', { seed: blank })).value(3, 0)).toBeNull();
	});

	it('refuses text beyond the 255 characters Replace takes', async () => {
		expect(
			await errorsOf(
				[
					'Range("A1").Replace "1", String(256, "b")',
					'Range("A1").Replace String(256, "b"), "1"',
					'Range("A1").Replace "1", String(255, "b")',
				],
				{ seed: numbers },
			),
		).toEqual([5, 5, 0]);
	});

	it('refuses rows and columns whose inherited formats are too many', async () => {
		const seed: TestBookOptions['seed'] = (session) =>
			session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 25 } }], {
				font: { bold: true },
			});
		expect(
			await errorsOf(
				['Rows("2:15000").Insert', 'Rows("2:200000").Insert', 'Rows("2:300").Insert'],
				{
					seed,
				},
			),
		).toEqual([1004, 1004, 0]);
	});

	it('deletes no locked row and clears no format of a locked cell', async () => {
		expect(
			await errorsOf(['Rows(9).Delete', 'Range("A1").ClearFormats', 'Columns("A").ClearFormats'], {
				seed(session) {
					numbers!(session);
					session.workbook.sheets[0]!.protection = {
						sheet: true,
						allow: ['deleteRows', 'formatCells'],
					};
				},
			}),
		).toEqual([1004, 1004, 1004]);
	});

	it('refuses wrong destinations and names the types it does not have', async () => {
		const { lines } = await runInBook(
			`On Error Resume Next
Range("A1:A2").AutoFill Range("A2:A6")
Debug.Print Err.Number: Err.Clear
Range("A1:A2").AutoFill Range("A1:A2")
Debug.Print Err.Number: Err.Clear
Range("A1:A2").AutoFill Range("A1:B6")
Debug.Print Err.Number: Err.Clear
Range("A1").FillDown
Debug.Print Err.Number: Err.Clear
Range("A1:A2").AutoFill Range("A1:A6"), xlGrowthTrend
Debug.Print Err.Number & " " & Err.Description`,
			{ seed: numbers },
		);
		expect(lines).toEqual([
			'1004',
			'1004',
			'1004',
			'1004',
			'445 Range.AutoFill with Type 10 is not supported.',
		]);
	});

	it('replaces in values and formulas as one step', async () => {
		const { lines, value, formula, session } = await runInBook(
			`Range("B1").Value = "foo and Foo"
Range("B2").Value = "foo"
Debug.Print Range("B1:B2").Replace("foo", "x", xlWhole)
Debug.Print Range("B1:B2").Replace(What:="foo", Replacement:="y", LookAt:=xlPart, MatchCase:=True)
Cells.Replace What:="A3", Replacement:="A4", LookAt:=xlPart
Debug.Print Range("B1").Replace("missing", "z")`,
			{ seed: numbers },
		);
		expect(lines).toEqual(['True', 'True', 'True']);
		expect([value(0, 1), value(1, 1), formula(0, 2)]).toEqual(['y and Foo', 'x', 'A4']);
		session.undo();
		expect(formula(0, 2)).toBe('A3');
	});
});
