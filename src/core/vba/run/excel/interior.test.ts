import { describe, expect, it } from 'vitest';
import { loadXlsx } from '../../../xlsx/read/index';
import { createEditSession } from '../../../xlsx/edit/session';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import type { Fill } from '../../../xlsx/model';
import { styleAt } from '../../../xlsx/styles';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import { excelHostExtras } from './index';
import { VbaHostObjects } from '../host-objects';
import { excelVbaHost, type VbaWorksheetPort } from '../office-excel';
import { VbaRunner } from '../runner';
import { channel } from '../test-channel';

// The worksheet port over a real edit session, so undo and saving are the product's own.
async function run(body: string, seed?: (session: ReturnType<typeof createEditSession>) => void) {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { recalc: false });
	seed?.(session);
	const sheet: VbaWorksheetPort = {
		name: 'Sheet1',
		codeName: 'Sheet1',
		read: () => null,
		write: () => {
			throw new Error('No content edits');
		},
		batch: (apply) => session.batch('VBA', apply),
		cellStyle: (row, col) => {
			const ws = workbook.sheets[0]!;
			return {
				style: styleAt(workbook, effectiveStyleId(ws, row, col)),
				defaultFont: styleAt(workbook, 0).font,
				theme: workbook.theme,
			};
		},
		applyStyle: (range, patch) => session.applyStyle(0, [range], patch),
	};
	const objects = new VbaHostObjects();
	const bindings = excelVbaHost({
		extras: excelHostExtras,
		name: () => 'Book.xlsm',
		activeSheet: () => 0,
		readOnly: () => false,
		sheets: () => [sheet],
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		objects,
		start: channel,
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
		const result = await runner.run('Edit');
		const fill = (row: number, col: number): Fill =>
			styleAt(workbook, effectiveStyleId(workbook.sheets[0]!, row, col)).fill;
		return { result, lines, fill, session, workbook };
	} finally {
		runner.dispose();
	}
}

describe('Range.Interior through the Excel Worker', () => {
	it('writes the patterns Excel saves and swaps Color and PatternColor with the pattern', async () => {
		const { result, fill, lines } = await run(`With Range("A1").Interior
 .Pattern = xlPatternGray8
 .PatternColor = RGB(255, 0, 0)
 .Color = RGB(0, 255, 0)
 Debug.Print .Pattern & " " & .Color & " " & .PatternColor
End With
With Range("A2").Interior
 .Color = RGB(255, 0, 0)
 .Pattern = xlPatternHorizontal
End With
With Range("A3").Interior
 .Pattern = xlPatternHorizontal
 .Color = RGB(0, 255, 0)
 .PatternColor = RGB(255, 0, 0)
 .Pattern = xlPatternSolid
 Debug.Print .Color & " " & .PatternColor
End With
Range("A4").Interior.Pattern = xlPatternGrid
Range("A5").Interior.PatternColor = RGB(255, 0, 0)`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['18 65280 255', '65280 255']);
		expect(fill(0, 0)).toEqual({
			type: 'pattern',
			pattern: 'gray0625',
			fgColor: { rgb: 'FFFF0000' },
			bgColor: { rgb: 'FF00FF00' },
		});
		expect(fill(1, 0)).toEqual({
			type: 'pattern',
			pattern: 'darkHorizontal',
			bgColor: { rgb: 'FFFF0000' },
		});
		expect(fill(2, 0)).toEqual({
			type: 'pattern',
			pattern: 'solid',
			fgColor: { rgb: 'FF00FF00' },
			bgColor: { rgb: 'FFFF0000' },
		});
		expect(fill(3, 0)).toEqual({ type: 'pattern', pattern: 'lightGrid' });
		expect(fill(4, 0)).toMatchObject({
			pattern: 'solid',
			fgColor: { indexed: 65 },
			bgColor: { rgb: 'FFFF0000' },
		});
	});

	it('reads the pattern of an empty cell, none, solid and Excel automatic', async () => {
		const { result, lines } = await run(`Debug.Print Range("A1").Interior.Pattern
Debug.Print Range("A1").Interior.ColorIndex
Debug.Print Range("A1").Interior.PatternColorIndex
Range("A1").Interior.Pattern = xlPatternAutomatic
Debug.Print Range("A1").Interior.Pattern
Range("A1").Interior.Pattern = xlPatternNone
Debug.Print Range("A1").Interior.Pattern
Debug.Print TypeName(Range("A1").Interior.Pattern)
Debug.Print Range("A1").Interior.ThemeColor`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['-4142', '-4142', '-4142', '1', '-4142', 'Long', '0']);
	});

	it('keeps palette indexes, theme slots and tints as written, and returns Null when mixed', async () => {
		const { result, lines, fill } = await run(`With Range("A1").Interior
 .ColorIndex = 3
 Debug.Print .ColorIndex & " " & .Color
End With
With Range("A2").Interior
 .ThemeColor = xlThemeColorAccent2
 .TintAndShade = 0.4
 Debug.Print .ThemeColor & " " & Round(.TintAndShade, 1)
End With
With Range("A3").Interior
 .Pattern = xlPatternHorizontal
 .PatternColorIndex = 5
 .ThemeColor = xlThemeColorDark1
 .TintAndShade = -0.25
 .PatternThemeColor = xlThemeColorLight2
 .PatternTintAndShade = 0.5
End With
Range("A4").Interior.ColorIndex = xlColorIndexNone
Range("A5").Interior.Color = RGB(255, 0, 0)
Debug.Print IsNull(Range("A1:A2").Interior.Pattern) & " " & Range("A1:A2").Interior.Pattern
Debug.Print IsNull(Range("A1:A2").Interior.ColorIndex)
Debug.Print IsNull(Range("A1:A2").Interior.TintAndShade)
Debug.Print Range("A1:A2").Interior.Color
Debug.Print Range("A5").Interior.ThemeColor`);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['3 255', '6 0.4', 'False 1', 'True', 'True', '0', '0']);
		expect(fill(0, 0)).toMatchObject({ pattern: 'solid', fgColor: { indexed: 10 } });
		expect(fill(1, 0)).toMatchObject({ fgColor: { theme: 5, tint: 0.4 } });
		expect(fill(2, 0)).toEqual({
			type: 'pattern',
			pattern: 'darkHorizontal',
			fgColor: { theme: 2, tint: 0.5 },
			bgColor: { theme: 1, tint: -0.25 },
		});
		expect(fill(3, 0)).toMatchObject({ pattern: 'none' });
	});

	it('gives each cell its own pattern and undoes the whole macro edit in one step', async () => {
		const { result, fill, session } = await run(
			`Range("A1:B2").Interior.Color = RGB(0, 0, 255)`,
			(s) => {
				s.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }], {
					fill: { type: 'pattern', pattern: 'darkUp', fgColor: { rgb: 'FF111111' } },
				});
			},
		);
		expect(result).toMatchObject({ ok: true });
		expect(fill(0, 0)).toMatchObject({
			pattern: 'darkUp',
			fgColor: { rgb: 'FF111111' },
			bgColor: { rgb: 'FF0000FF' },
		});
		expect(fill(1, 1)).toMatchObject({ pattern: 'solid', fgColor: { rgb: 'FF0000FF' } });
		session.undo();
		expect(fill(0, 0)).toMatchObject({ pattern: 'darkUp', fgColor: { rgb: 'FF111111' } });
		expect(fill(0, 0)).not.toHaveProperty('bgColor');
		expect(fill(1, 1)).toEqual({ type: 'pattern', pattern: 'none' });
	});

	it('survives saving and reopening the workbook', async () => {
		const { result, workbook } = await run(`With Range("B2").Interior
 .Pattern = xlPatternLightUp
 .PatternColor = RGB(1, 2, 3)
 .ThemeColor = xlThemeColorAccent1
 .TintAndShade = 0.5
End With`);
		expect(result).toMatchObject({ ok: true });
		const back = await loadXlsx(await saveXlsx(workbook));
		expect(styleAt(back, effectiveStyleId(back.sheets[0]!, 1, 1)).fill).toEqual({
			type: 'pattern',
			pattern: 'lightUp',
			fgColor: { rgb: 'FF010203' },
			bgColor: { theme: 4, tint: 0.5 },
		});
	});

	it.each([
		'Range("A1").Interior.Pattern = 9999',
		'Range("A1").Interior.Pattern = xlPatternLinearGradient',
		'Range("A1").Interior.ColorIndex = 57',
		'Range("A1").Interior.ColorIndex = 0',
		'Range("A1").Interior.ThemeColor = 13',
		'Range("A1").Interior.TintAndShade = 1.5',
		'Range("A1").Interior.PatternColorIndex = xlColorIndexNone',
		'Range("A1:A4097").Interior.Pattern = xlPatternSolid',
		'Debug.Print Range("A1:A4097").Interior.Pattern',
		'Range("A1:A4096,C1").Interior.Pattern = xlPatternSolid',
	])('refuses %s with error 1004 and changes nothing', async (body) => {
		const { result, fill } = await run(body);
		expect(result).toMatchObject({ ok: false, error: { number: 1004 } });
		expect(fill(0, 0)).toEqual({ type: 'pattern', pattern: 'none' });
	});

	it('treats a gradient as an empty fill when a color is written, as Excel does', async () => {
		const gradient = {
			type: 'gradient',
			gradient: 'linear',
			degree: 90,
			stops: [
				{ position: 0, color: { rgb: 'FFFF0000' } },
				{ position: 1, color: { rgb: 'FF0000FF' } },
			],
		} as never;
		const { result, fill } = await run(
			`Range("A1").Interior.Color = 255
Range("A2").Interior.ColorIndex = 3
Range("A3").Interior.ThemeColor = 5
Range("A4").Interior.PatternColor = 255
Range("A5").Interior.PatternThemeColor = 5
Range("A6").Interior.TintAndShade = 0.5
Range("A7").Interior.PatternTintAndShade = 0.5
Range("A8").Interior.ColorIndex = xlColorIndexNone
Range("A9").Interior.PatternColorIndex = 3`,
			(session) =>
				session.applyStyle(0, [{ start: { row: 0, col: 0 }, end: { row: 8, col: 0 } }], {
					fill: gradient,
				}),
		);
		expect(result).toMatchObject({ ok: true });
		const solid = (fgColor: object, bgColor: object) => ({
			type: 'pattern',
			pattern: 'solid',
			fgColor,
			bgColor,
		});
		expect([0, 1, 2, 3, 4, 5, 6, 7, 8].map((row) => fill(row, 0))).toEqual([
			solid({ rgb: 'FFFF0000' }, { indexed: 64 }),
			solid({ indexed: 10 }, { indexed: 64 }),
			solid({ theme: 4 }, { indexed: 64 }),
			solid({ indexed: 65 }, { rgb: 'FFFF0000' }),
			solid({ indexed: 65 }, { theme: 4 }),
			gradient,
			gradient,
			{ type: 'pattern', pattern: 'none' },
			solid({ indexed: 65 }, { indexed: 10 }),
		]);
	});

	it('raises an error for an Interior member it does not model', async () => {
		const { result } = await run('Debug.Print Range("A1").Interior.Gradient');
		expect(result).toMatchObject({ ok: false });
	});
});
