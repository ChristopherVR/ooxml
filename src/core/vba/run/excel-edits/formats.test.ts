import { describe, expect, it } from 'vitest';
import { errorsOf, runInBook, type TestBookOptions } from './test-book';

describe('the formats the macro recorder writes', () => {
	it('writes and reads the block of the Alignment tab', async () => {
		const { result, lines, style, session } = await runInBook(
			`With Range("B2:C3")
.HorizontalAlignment = xlCenter
.VerticalAlignment = xlBottom
.WrapText = True
.Orientation = 45
.AddIndent = False
.IndentLevel = 0
.ShrinkToFit = False
.ReadingOrder = xlContext
.MergeCells = False
Debug.Print .HorizontalAlignment & " " & .VerticalAlignment & " " & .WrapText & " " & .Orientation
End With
Debug.Print IsNull(Range("A1:B2").HorizontalAlignment)
Debug.Print Range("A1").HorizontalAlignment & " " & Range("A1").VerticalAlignment & " " & Range("A1").Orientation`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['-4108 -4107 True 45', 'True', '1 -4107 -4128']);
		expect(style(2, 2).alignment).toMatchObject({ horizontal: 'center', wrapText: true });
		while (session.canUndo()) session.undo();
		expect(style(2, 2).alignment?.horizontal).toBeUndefined();
	});

	it('refuses values outside the enumerations with 1004', async () => {
		expect(
			await errorsOf([
				'Range("A1").HorizontalAlignment = 99',
				'Range("A1").VerticalAlignment = 99',
				'Range("A1").Orientation = 91',
				'Range("A1").IndentLevel = 251',
				'Range("A1").ColumnWidth = 256',
				'Range("A1").RowHeight = 410',
				'Range("A1").Font.ColorIndex = 57',
				'Range("A1").Font.ThemeColor = 13',
				'Range("A1").Borders(13).LineStyle = xlContinuous',
				'Range("A1").Borders(xlEdgeLeft).LineStyle = 99',
				'Range("A1:B2").Hidden = True',
				'Range("A1:B2").AutoFit',
			]),
		).toEqual(Array(12).fill(1004));
	});

	it('formats whole columns without a cell for every row', async () => {
		const { result, ws, workbook, lines } = await runInBook(
			`Columns("B:D").HorizontalAlignment = xlRight
Columns("B").NumberFormat = "0.0"
Cells.Font.Name = "Arial"
Columns("B").Borders(xlEdgeLeft).LineStyle = xlContinuous
Debug.Print Range("C500000").HorizontalAlignment & " " & Range("B9").NumberFormat`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['-4152 0.0']);
		expect(ws.rows.size).toBeLessThan(10);
		const column = ws.columns.find(({ min, max }) => min <= 1 && max >= 1)!;
		expect(workbook.styles[column.styleId!]).toMatchObject({
			alignment: { horizontal: 'right' },
			border: { left: { style: 'thin' } },
			font: { name: 'Arial' },
		});
	});

	it('refuses more cells than one call may visit', async () => {
		expect(
			await errorsOf([
				'Range("A1:Z100000").HorizontalAlignment = xlCenter',
				'Rows("1:900000").RowHeight = 20',
				'Range("A1:Z100000").Borders.LineStyle = xlContinuous',
			]),
		).toEqual([1004, 1004, 1004]);
	});

	it('keeps formats of a protected sheet unless its protection allows them', async () => {
		const protect = (allow: string[]): TestBookOptions => ({
			seed(session) {
				session.workbook.sheets[0]!.protection = { sheet: true, allow };
			},
		});
		const statements = [
			'Range("A1").HorizontalAlignment = xlCenter',
			'Range("A1").Borders.LineStyle = xlContinuous',
			'Columns(1).ColumnWidth = 12',
			'Rows(1).RowHeight = 12',
		];
		expect(await errorsOf(statements, protect([]))).toEqual([1004, 1004, 1004, 1004]);
		expect(await errorsOf(statements, protect(['formatCells', 'formatColumns']))).toEqual([
			0, 0, 0, 1004,
		]);
	});

	it('leaves a locked cell locked when a style would open it', async () => {
		const { result, style } = await runInBook('Range("A1").Style = "Open"', {
			seed(session) {
				const { styles, namedStyles, sheets } = session.workbook;
				namedStyles!.push({
					name: 'Open',
					style: { ...styles[0]!, numFmt: '0.00', protection: { locked: false } },
				});
				sheets[0]!.protection = { sheet: true, allow: ['formatCells'] };
			},
		});
		expect(result).toMatchObject({ ok: true });
		expect(style(0, 0).numFmt).toBe('0.00');
		expect(style(0, 0).protection?.locked).not.toBe(false);
	});

	it('counts the cells of all areas before it draws borders', async () => {
		expect(
			await errorsOf([
				'Union(Range("A1:CV900"), Range("A1001:CV1900")).Borders.LineStyle = xlContinuous',
			]),
		).toEqual([1004]);
	});

	it('sets fonts by theme, palette and style name', async () => {
		const { lines, style } = await runInBook(
			`With Range("A1").Font
Debug.Print .FontStyle
.ThemeColor = xlThemeColorAccent1
.TintAndShade = 0.4
Debug.Print .ThemeColor & " " & .TintAndShade
.ColorIndex = 3
Debug.Print .Color & " " & .ColorIndex
.FontStyle = "Bold Italic"
.Superscript = True
End With`,
		);
		expect(lines).toEqual(['Regular', '5 0.4', '255 3']);
		expect(style(0, 0).font).toMatchObject({ bold: true, italic: true });
	});
});

describe('Range.Borders and BorderAround', () => {
	it('draws the edges and inside lines the recorder writes', async () => {
		const { result, style, lines } = await runInBook(
			`Range("B2:C3").Borders(xlDiagonalDown).LineStyle = xlNone
With Range("B2:C3").Borders(xlEdgeLeft)
.LineStyle = xlContinuous
.ColorIndex = 0
.TintAndShade = 0
.Weight = xlThin
End With
Range("B2:C3").Borders(xlInsideHorizontal).LineStyle = xlDouble
Range("E5:F6").BorderAround Weight:=xlMedium, Color:=255
Debug.Print Range("A1").Borders.LineStyle & " " & Range("A1").Borders.Count
Debug.Print Range("E5").Borders(xlEdgeTop).Weight & " " & Range("E5").Borders(xlEdgeTop).Color
Debug.Print Range("F5").Borders(xlEdgeLeft).LineStyle`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(style(1, 1).border?.left?.style).toBe('thin');
		expect(style(1, 2).border?.left).toBeUndefined();
		expect(style(1, 1).border?.bottom?.style ?? style(2, 1).border?.top?.style).toBe('double');
		expect(lines).toEqual(['-4142 6', '-4138 255', '-4142']);
	});

	it('keeps weight and color when only the line style changes, as measured in Excel', async () => {
		const { lines } = await runInBook(
			`With Range("B2").Borders(xlEdgeBottom)
.LineStyle = xlContinuous
.Weight = xlMedium
.Color = 255
.LineStyle = xlDash
Debug.Print .LineStyle & " " & .Weight & " " & .Color
.LineStyle = xlNone
.LineStyle = xlContinuous
Debug.Print .Weight & " " & .Color
End With
Debug.Print Range("B3").Borders(xlEdgeTop).LineStyle`,
		);
		expect(lines).toEqual(['-4115 -4138 255', '2 0', '1']);
	});
});

describe('sizes', () => {
	it('sets, hides and fits rows and columns', async () => {
		const { result, lines, ws } = await runInBook(
			`Range("A1").Value = "A long text that needs room"
Columns("A:B").ColumnWidth = 12.5
Rows("2:3").RowHeight = 20.1
Debug.Print Range("B1").ColumnWidth & " " & Range("A3").RowHeight
Debug.Print IsNull(Range("A1:C1").ColumnWidth)
Columns("B").Hidden = True
Debug.Print Columns("B").Hidden & " " & IsNull(Columns("A:B").Hidden) & " " & Columns("B").ColumnWidth
Range("B4").EntireColumn.Hidden = False
Columns("A").AutoFit
Debug.Print Columns("A").ColumnWidth > 15`,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['12.57 20', 'True', 'True True 0', 'True']);
		expect(ws.columns.some((column) => column.hidden)).toBe(false);
	});
});
