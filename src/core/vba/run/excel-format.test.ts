import { describe, expect, it } from 'vitest';
import type { CellRange } from '../../xlsx/address';
import type { CellStyle } from '../../xlsx/model';
import { patchStyle } from '../../xlsx/styles';
import { DEFAULT_THEME, defaultCellStyle } from '../../xlsx/workbook';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, readOnly = false, support = true) {
	const objects = new VbaHostObjects();
	const styles = new Map<string, CellStyle>();
	const base = defaultCellStyle();
	const lines: string[] = [];
	let reads = 0,
		batches = 0;
	const edit = (area: CellRange, update: (style: CellStyle) => CellStyle) => {
		for (let r = area.start.row; r <= area.end.row; r++)
			for (let c = area.start.col; c <= area.end.col; c++) {
				const key = r + ':' + c;
				styles.set(key, update(styles.get(key) ?? base));
			}
	};
	const sheet: VbaWorksheetPort = {
		name: 'Data',
		codeName: 'Sheet1',
		read: () => null,
		write: () => {
			throw new Error('No content edits');
		},
		batch: (apply) => {
			batches++;
			apply();
		},
		...(support
			? ({
					cellStyle: (r, c) => {
						reads++;
						return {
							style: styles.get(r + ':' + c) ?? base,
							defaultFont: base.font,
							theme: DEFAULT_THEME,
						};
					},
					applyStyle: (area, patch) => edit(area, (style) => patchStyle(style, patch)),
					clearFormats: (area) => edit(area, () => base),
				} satisfies Partial<VbaWorksheetPort>)
			: {}),
	};
	const bindings = excelVbaHost({
		name: () => 'Style.xlsm',
		activeSheet: () => 0,
		readOnly: () => readOnly,
		sheets: () => [sheet],
	})(objects);
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [
				{
					name: 'Main',
					kind: 'standard',
					source: 'Option Explicit\nSub Edit()\n' + body + '\nEnd Sub',
				},
				{
					name: 'Sheet1',
					kind: 'document',
					source:
						'Private Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print "unexpected change"\nEnd Sub',
				},
			],
			documentObjects: [
				{ module: 'Sheet1', object: bindings.documentObject!('Sheet1', 'Worksheet')! },
			],
		});
		expect(loaded.diagnostics).toEqual([]);
		const result = await runner.run('Edit');
		return { result, base, styles, lines, reads, batches };
	} finally {
		runner.dispose();
	}
}

describe('Range formatting through the Excel Worker', () => {
	it('applies and reads font, fill and wrapping through held objects without a content event', async () => {
		const { result, lines, styles } = await run(`Dim f As Object
Set f = Cells(1, 1).Font
With f
 .Name = "Arial"
 .Size = 14.333
 .Bold = True
 .Italic = True
 .Strikethrough = True
 .Underline = xlUnderlineStyleDoubleAccounting
 .Color = RGB(17, 34, 51)
 Debug.Print .Parent.Address
 Debug.Print .Name
 Debug.Print .Size
 Debug.Print .Bold And .Italic And .Strikethrough
 Debug.Print .Underline
 Debug.Print TypeName(.Underline)
 Debug.Print .Color = RGB(17, 34, 51)
 Debug.Print TypeName(.Color)
End With
With Range("A1")
 .Interior.Color = RGB(4, 5, 6)
 .WrapText = True
 Debug.Print .Interior.Color = RGB(4, 5, 6)
 Debug.Print .WrapText
End With`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual([
			'$A$1',
			'Arial',
			'14.35',
			'True',
			'5',
			'Long',
			'True',
			'Double',
			'True',
			'True',
		]);
		expect(styles.get('0:0')).toMatchObject({
			font: {
				name: 'Arial',
				size: 14.35,
				bold: true,
				italic: true,
				strike: true,
				underline: 'doubleAccounting',
				color: { rgb: 'FF112233' },
			},
			fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FF040506' } },
			alignment: { wrapText: true },
		});
		expect(styles.get('0:0')?.font.scheme).toBeUndefined();
	});

	it.each(['A1:B1', 'A1,C2'])(
		'returns Null for mixed font properties and zero for mixed fill colors in %s',
		async (address) => {
			const { result, lines } = await run(`With Range("A1")
 .Font.Name = "Arial"
 .Font.Bold = True
 .Font.Italic = True
 .Font.Strikethrough = True
 .Font.Underline = True
 .Font.Size = 19
 .Font.Color = vbRed
 .Interior.Color = vbYellow
 .WrapText = True
End With
With Range("${address}")
 Debug.Print IsNull(.Font.Name) And IsNull(.Font.Size)
 Debug.Print IsNull(.Font.Bold) And IsNull(.Font.Italic) And IsNull(.Font.Strikethrough)
 Debug.Print IsNull(.Font.Underline) And IsNull(.Font.Color)
 Debug.Print IsNull(.WrapText)
 Debug.Print .Interior.Color
End With`);
			expect(result).toMatchObject({ ok: true });
			expect(lines).toEqual(['True', 'True', 'True', 'True', '0']);
		},
	);

	it('distinguishes matching theme and explicit colors and coerces Excel format values', async () => {
		const { result, lines } = await run(`With Range("A1")
 .Font.Color = vbBlack
 .Interior.Color = vbWhite
 .Font.Size = "15.025"
 .Font.Italic = "True"
 Debug.Print .Font.Size
 Debug.Print .Font.Italic
 Debug.Print .Interior.Color
End With
With Range("A1:B1")
 Debug.Print IsNull(.Font.Color)
 Debug.Print .Interior.Color
End With
Range("A1").Font.Color = 2.5
Debug.Print Range("A1").Font.Color`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['15.05', 'True', '16777215', 'True', '0', '2']);
	});

	it('batches each multi-area edit, clears formats only on targeted cells and preserves neighboring cells', async () => {
		const { result, lines, base, styles, batches } = await run(`Range("B1").Font.Bold = True
With Range("A1,C1")
 .Font.Underline = xlUnderlineStyleDouble
 Debug.Print .Font.Underline
 .Font.Underline = False
 Debug.Print .Font.Underline
 .Interior.Color = vbBlue
 Debug.Print .Interior.Color
 .ClearFormats
 Debug.Print .Interior.Color
 Debug.Print .WrapText
End With`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['-4119', '-4142', '16711680', '16777215', 'False']);
		expect(styles.get('0:0')).toEqual(base);
		expect(styles.get('0:2')).toEqual(base);
		expect(styles.get('0:1')?.font.bold).toBe(true);
		expect(batches).toBe(4);
	});

	it.each([
		'Range("A1").Font.Name = String(32, "x")',
		'Range("A1").Font.Size = 410',
		'Range("A1").Font.Underline = 0',
		'Debug.Print Range("A1:A4097").Font.Bold',
		'Range("A1:A4096,C1").Interior.Color = vbRed',
		'Columns(1).WrapText = True',
		'Range("A1:A4097").ClearFormats',
	])('rejects %s without touching cell data', async (body) => {
		const { result, reads, styles, batches } = await run(body);
		expect(result).toMatchObject({ ok: false, error: { number: 1004 } });
		expect([reads, batches, styles.size]).toEqual([0, 0, 0]);
	});

	it.each(['Font.Bold = True', 'Interior.Color = 1', 'WrapText = True', 'ClearFormats'])(
		'requires writable callbacks for %s',
		async (action) => {
			const body = 'Range("A1").' + action;
			expect((await run(body, true)).result).toMatchObject({ ok: false, error: { number: 1004 } });
			expect((await run(body, false, false)).result).toMatchObject({
				ok: false,
				error: { number: 438 },
			});
		},
	);
});
