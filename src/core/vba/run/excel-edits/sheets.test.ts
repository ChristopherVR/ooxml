import { describe, expect, it } from 'vitest';
import { errorsOf, runInBook } from './test-book';

const tabs = (workbook: { sheets: readonly { name: string }[] }) =>
	workbook.sheets.map((sheet) => sheet.name);

describe('Sheets.Add and Worksheet.Copy, Move and Delete', () => {
	it('adds before the active sheet, shows it and returns it', async () => {
		const { result, workbook, shown, lines } = await runInBook(
			`Sheets.Add.Name = "New"
Debug.Print ActiveSheet.Name
Sheets.Add After:=ActiveSheet
Debug.Print ActiveSheet.Index
Worksheets.Add After:=Sheets(Sheets.Count), Count:=2
Debug.Print Sheets.Count`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(tabs(workbook)[0]).toBe('New');
		expect(lines).toEqual(['New', '2', '6']);
		expect(shown()).toBe(4);
	});

	it('copies and moves within the workbook and shows the sheet', async () => {
		const { result, workbook, lines } = await runInBook(
			`Range("A1").Value = 5
Sheets("Sheet1").Copy After:=Sheets(2)
Debug.Print ActiveSheet.Name & " " & Range("A1").Value
Sheets("Data").Move Before:=Sheets(1)
Debug.Print ActiveSheet.Name`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(tabs(workbook)).toEqual(['Data', 'Sheet1', 'Sheet1 (2)']);
		expect(lines).toEqual(['Sheet1 (2) 5', 'Data']);
	});

	it('deletes without a question, as a step the user can undo', async () => {
		const { result, workbook, session, lines } = await runInBook(
			`Application.DisplayAlerts = False
Sheets("Data").Delete
Application.DisplayAlerts = True
Debug.Print Sheets.Count & " " & Application.DisplayAlerts`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['1 True']);
		session.undo();
		expect(tabs(workbook)).toEqual(['Sheet1', 'Data']);
	});

	it('refuses the last visible sheet, two places at once and new workbooks', async () => {
		expect(
			await errorsOf([
				'Sheets.Add Sheets(1), Sheets(2)',
				'Sheets.Add Count:=0',
				'Sheets.Add Count:=256',
				'Sheets.Add Type:=xlFillCopy',
				'Sheets(1).Copy',
				'Sheets(1).Move',
				'Sheets(2).Delete',
				'Sheets(1).Delete',
			]),
		).toEqual([1004, 1004, 1004, 445, 445, 445, 0, 1004]);
	});

	it('colors tabs', async () => {
		const { lines, workbook } = await runInBook(
			`Debug.Print ActiveSheet.Tab.ColorIndex & " " & ActiveSheet.Tab.Color
ActiveSheet.Tab.Color = 255
Debug.Print ActiveSheet.Tab.Color
ActiveSheet.Tab.ColorIndex = xlNone
Sheets("Data").Tab.ThemeColor = 5`,
		);
		expect(lines).toEqual(['-4142 False', '255']);
		expect(workbook.sheets[0]!.tabColor).toBeUndefined();
		expect(workbook.sheets[1]!.tabColor?.theme).toBeDefined();
	});
});

describe('the events of these edits', () => {
	const thisWorkbook = `Private Sub Workbook_NewSheet(ByVal Sh As Object)
Debug.Print "new " & Sh.Index
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
Debug.Print "on " & Sh.Index
End Sub
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
Debug.Print "off " & Sh.Name
End Sub`;

	it('raises NewSheet, Deactivate and Activate for Add and no NewSheet for Copy', async () => {
		const { lines } = await runInBook(
			`Sheets.Add
Debug.Print "-"
Sheets("Data").Copy Before:=Sheets(1)`,
			{ thisWorkbook },
		);
		expect(lines).toEqual([
			'new 1',
			'off Sheet1',
			'on 1',
			'-',
			expect.stringMatching(/^off /),
			'on 1',
		]);
	});

	it('switches from the first sheet to the one that takes its place', async () => {
		const { result, lines } = await runInBook(
			`Sheets("Data").Move Before:=Sheets(1)
Debug.Print "-"
ActiveSheet.Move After:=Sheets(2)
ActiveSheet.Activate
Debug.Print "-"
Sheets(1).Activate
Debug.Print "-"
ActiveSheet.Delete`,
			{ thisWorkbook },
		);
		expect(result).toMatchObject({ ok: true });
		// A sheet that is gone cannot be named, so only the other one hears of the deletion.
		expect(lines).toEqual(['off Sheet1', 'on 1', '-', '-', 'off Data', 'on 1', '-', 'on 1']);
	});

	it('raises Calculate for an edit between formats once', async () => {
		const { lines } = await runInBook(
			`Range("A1").Font.Bold = True
Range("A1").Value = 2
Range("A1").NumberFormat = "0.00"
Columns(1).ColumnWidth = 20
Debug.Print Range("C1").Value`,
			{
				seed(session) {
					session.setCellInput(0, 0, 1, '=A1*2');
					session.setCellInput(0, 0, 2, '=CELL("format",A1)');
				},
				sheet: `Private Sub Worksheet_Calculate()
Debug.Print "calculate"
End Sub`,
			},
		);
		// CELL still reads the new format, which Excel shows only after its next calculation.
		expect(lines).toEqual(['calculate', 'F2']);
	});

	it('raises Calculate before Change for a value, and neither for a format', async () => {
		const { lines } = await runInBook(
			`Range("A1").Value = 2
Debug.Print "-"
Range("A1").Font.Bold = True
Range("A1").HorizontalAlignment = xlCenter
Range("D9").Value = 1`,
			{
				seed: (session) => session.setCellInput(0, 0, 1, '=A1*2'),
				sheet: `Private Sub Worksheet_Change(ByVal Target As Range)
Debug.Print "change " & Target.Address & " " & Range("B1").Value
End Sub
Private Sub Worksheet_Calculate()
Debug.Print "calculate"
End Sub`,
			},
		);
		expect(lines).toEqual(['calculate', 'change $A$1 4', '-', 'change $D$9 4']);
	});

	it('raises nothing while EnableEvents is off', async () => {
		const { lines } = await runInBook(
			`Application.EnableEvents = False
Sheets.Add
Application.EnableEvents = True`,
			{ thisWorkbook },
		);
		expect(lines).toEqual([]);
	});

	it('raises Calculate and Change in the order of Excel', async () => {
		const { lines } = await runInBook(
			`Range("A1").Cut Range("C1")
Debug.Print "-"
Range("A2").Replace "1", "2"
Debug.Print "-"
Range("D9").Delete xlShiftUp`,
			{
				seed(session) {
					session.setRangeValues(0, { row: 0, col: 0 }, [[1], [1]]);
					session.setCellInput(0, 0, 5, '=A1+A2');
				},
				sheet: `Private Sub Worksheet_Change(ByVal Target As Range)
Debug.Print Target.Address
End Sub
Private Sub Worksheet_Calculate()
Debug.Print "calculate"
End Sub`,
			},
		);
		expect(lines).toEqual([
			...['$A$1', '$C$1', 'calculate', '-'],
			...['$A$2', 'calculate', '-', 'calculate', '$D$9'],
		]);
	});

	it('forgets what was computed while EnableEvents was off', async () => {
		const { result, lines, value } = await runInBook('Range("A1").Value = 5', {
			seed: (session) => session.setCellInput(0, 0, 5, '=A1*2'),
			sheet: `Private Sub Worksheet_Calculate()
Debug.Print "calculate"
Application.EnableEvents = False
Range("A1").Value = Range("A1").Value + 1
Application.EnableEvents = True
End Sub`,
		});
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['calculate']);
		expect(value(0, 5)).toBe(12);
	});

	it('raises one Change with the cells an edit touched', async () => {
		const { lines } = await runInBook(
			`Range("A1:A2").Copy Range("C1")
Rows(1).Insert
Range("C2:C4").FillDown
Range("A1:C4").Sort Range("A1")`,
			{
				seed: (session) => session.setCellValue(0, 0, 0, 'a'),
				sheet: `Private Sub Worksheet_Change(ByVal Target As Range)
Debug.Print Target.Address
End Sub`,
			},
		);
		expect(lines).toEqual(['$C$1:$C$2', '$1:$1', '$C$2:$C$4']);
	});
});
