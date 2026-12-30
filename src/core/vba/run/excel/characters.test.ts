import { describe, expect, it } from 'vitest';
import { loadXlsx } from '../../../xlsx/read/index';
import { createEditSession } from '../../../xlsx/edit/session';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import { getCell } from '../../../xlsx/cells';
import { styleAt } from '../../../xlsx/styles';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import { excelHostExtras } from './index';
import { VbaHostObjects } from '../host-objects';
import { excelVbaHost, type VbaWorksheetPort } from '../office-excel';
import { VbaRunner } from '../runner';
import { channel } from '../test-channel';

async function run(body: string, seed?: (session: ReturnType<typeof createEditSession>) => void) {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { recalc: false });
	seed?.(session);
	const ws = workbook.sheets[0]!;
	const sheet: VbaWorksheetPort = {
		name: 'Sheet1',
		codeName: 'Sheet1',
		read: (row, col) => getCell(ws, row, col)?.value ?? null,
		write: () => {
			throw new Error('No content edits');
		},
		batch: (apply) => session.batch('VBA', apply),
		cellStyle: (row, col) => ({
			style: styleAt(workbook, effectiveStyleId(ws, row, col)),
			defaultFont: styleAt(workbook, 0).font,
			theme: workbook.theme,
		}),
		applyStyle: (range, patch) => session.applyStyle(0, [range], patch),
		richText: (row, col) => {
			const cell = getCell(ws, row, col);
			if (!cell || cell.formula !== undefined || typeof cell.value !== 'string') return undefined;
			return { text: cell.value, runs: cell.richText };
		},
		setRichText: (row, col, runs) => session.setCellRichText(0, row, col, runs),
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
		return { result, lines, session, workbook, ws };
	} finally {
		runner.dispose();
	}
}
const seed = (session: ReturnType<typeof createEditSession>) => {
	session.setCellValue(0, 0, 0, 'hello world');
	session.setCellValue(0, 1, 0, 12345);
	session.setCellInput(0, 2, 0, '="abc"&"def"');
};
const bold = (runs: readonly { text: string; font?: { bold?: boolean } }[] | undefined) =>
	runs?.map((run) => `${run.text}:${run.font?.bold ? 'b' : '-'}`);

describe('Range.Characters(Start, Length).Font', () => {
	it('splits a plain text cell into runs, reads mixed values as Null and undoes in one step', async () => {
		const { result, lines, ws, session } = await run(
			`Dim r As Range: Set r = Range("A1")
r.Characters(2, 3).Font.Bold = True
Debug.Print r.Characters(2, 3).Font.Bold & " " & IsNull(r.Characters(1, 3).Font.Bold) & " " & r.Characters(2, 3).Text
r.Characters(2, 3).Font.Color = 255
Debug.Print r.Characters(2, 3).Font.Color & " " & r.Characters(6).Font.Bold`,
			seed,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['True True ell', '255 False']);
		expect(bold(getCell(ws, 0, 0)?.richText)).toEqual(['h:-', 'ell:b', 'o world:-']);
		session.undo();
		expect(bold(getCell(ws, 0, 0)?.richText)).toEqual(['h:-', 'ell:b', 'o world:-']);
		session.undo();
		expect(getCell(ws, 0, 0)?.richText).toBeUndefined();
	});

	it('clips start and length like Excel and treats length 0 as one character', async () => {
		const { result, lines, ws } = await run(
			`Dim r As Range: Set r = Range("A1")
Debug.Print r.Characters(9, 10).Text & "|" & r.Characters(20, 1).Text & "|" & r.Characters(5).Text
r.Characters(12, 1).Font.Italic = True
r.Characters(20, 1).Font.Italic = True
Debug.Print r.Characters(1, 11).Font.Italic
r.Characters(3, 0).Font.Bold = True
Debug.Print r.Characters(3, 1).Font.Bold & " " & r.Characters(2, 1).Font.Bold
r.Characters(0, 2).Font.Underline = xlUnderlineStyleSingle
Debug.Print r.Characters(1, 1).Font.Underline & " " & r.Characters(2, 1).Font.Underline`,
			seed,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['rld||o world', 'False', 'True False', '2 -4142']);
		expect(ws.rows.get(0)?.get(0)?.richText?.length).toBeGreaterThan(1);
	});

	it('folds a change of the whole text into the cell format and drops the runs', async () => {
		const { result, ws, workbook } = await run(
			`Range("A1").Characters(1, 5).Font.Bold = True
Range("A1").Characters(6, 6).Font.Bold = True`,
			seed,
		);
		expect(result).toMatchObject({ ok: true });
		expect(getCell(ws, 0, 0)?.richText).toBeUndefined();
		expect(styleAt(workbook, effectiveStyleId(ws, 0, 0)).font.bold).toBe(true);
	});

	it('formats the whole cell for a number or a formula, and refuses a range of several cells', async () => {
		const { result, workbook, ws, session } = await run(
			`Range("A2").Characters(1, 2).Font.Bold = True
Range("A3").Characters(1, 2).Font.Italic = True
Debug.Print Range("A2").Characters(1, 2).Font.Bold & " " & Range("A3").Characters(1, 1).Font.Italic
Dim v: v = Range("A1:A2").Characters(1, 2).Font.Bold`,
			seed,
		);
		expect(result).toMatchObject({ ok: false });
		expect(styleAt(workbook, effectiveStyleId(ws, 1, 0)).font.bold).toBe(true);
		expect(styleAt(workbook, effectiveStyleId(ws, 2, 0)).font.italic).toBe(true);
		session.undo();
		session.undo();
		expect(styleAt(workbook, effectiveStyleId(ws, 1, 0)).font.bold).toBeFalsy();
	});

	it('bounds the runs one cell may carry', async () => {
		const { result, ws } = await run(`Range("A1").Characters(1, 1).Font.Bold = True`, (session) => {
			session.setCellValue(0, 0, 0, 'x'.repeat(1100));
			session.setCellRichText(
				0,
				0,
				0,
				Array.from({ length: 1100 }, (_, i) => ({ text: 'x', font: { size: 8 + (i % 2) } })),
			);
		});
		expect(result).toMatchObject({ ok: false });
		expect(getCell(ws, 0, 0)?.richText?.length).toBe(1100);
	});

	it('never splits a surrogate pair, so the runs survive a shared session', async () => {
		const { result, ws } = await run(
			`Range("A1").Characters(2, 1).Font.Bold = True
Range("A1").Characters(5, 1).Font.Italic = True`,
			(session) => session.setCellValue(0, 0, 0, 'a\u{1F600}b\u{1F600}c'),
		);
		expect(result).toMatchObject({ ok: true });
		const runs = getCell(ws, 0, 0)?.richText ?? [];
		expect(runs.map((run) => run.text)).toEqual(['a', '\u{1F600}', 'b', '\u{1F600}', 'c']);
		const lone = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/;
		for (const run of runs) expect(run.text).not.toMatch(lone);
	});

	it('refuses a negative start or length', async () => {
		for (const call of ['Characters(-1, 2)', 'Characters(1, -1)']) {
			const { result } = await run(`Dim v: v = Range("A1").${call}.Text`, seed);
			expect(result).toMatchObject({ ok: false });
		}
	});

	it('keeps the other runs through save and reload', async () => {
		const { result, workbook } = await run(
			`Range("A1").Characters(2, 3).Font.Bold = True
Range("A1").Characters(7, 5).Font.Size = 20
Range("A1").Characters(7, 2).Font.Color = 255`,
			seed,
		);
		expect(result).toMatchObject({ ok: true });
		const back = await loadXlsx(await saveXlsx(workbook));
		const runs = getCell(back.sheets[0]!, 0, 0)?.richText;
		expect(runs?.map((run) => run.text)).toEqual(['h', 'ell', 'o ', 'wo', 'rld']);
		expect(runs?.map((run) => run.font?.bold ?? false)).toEqual([false, true, false, false, false]);
		expect(runs?.map((run) => run.font?.size)).toEqual(
			[11, 11, 11, 20, 20].map((n, i) => runs?.[i]?.font?.size ?? n),
		);
		expect(runs?.[3]?.font?.color).toMatchObject({ rgb: 'FFFF0000' });
		expect(runs?.[4]?.font?.size).toBe(20);
	});
});

describe('Range.Font over rich text', () => {
	const rich = (session: ReturnType<typeof createEditSession>) => {
		seed(session);
		session.setCellRichText(0, 0, 0, [
			{ text: 'hello', font: { name: 'Arial', size: 14, bold: true, color: { rgb: 'FFFF0000' } } },
			{ text: ' world', font: { name: 'Arial', size: 14 } },
		]);
	};

	it('reads a property that differs between the runs as Null, and a common one of the runs', async () => {
		const { result, lines } = await run(
			`With Range("A1").Font
Debug.Print IsNull(.Bold); IsNull(.Color); .Size; .Name; .Italic
End With
Range("A2").Font.Size = 14
With Range("A1:A2").Font
Debug.Print .Size; IsNull(.Name); IsNull(.Bold); .Underline
End With
Debug.Print IsNull(Range("A2,A1").Font.Bold); Range("A2").Font.Bold; Range("A1").WrapText; Range("A1").Interior.Color`,
			rich,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual([
			'TrueTrue 14 ArialFalse',
			'14 TrueTrue-4142',
			'TrueFalseFalse 16777215',
		]);
	});

	it('sets one property on every run, keeps the others and undoes in one step', async () => {
		const { result, lines, ws, session } = await run(
			`Range("A1:A3").Font.Bold = True
Debug.Print Range("A1").Font.Bold; Range("A1:A3").Font.Bold; IsNull(Range("A1").Font.Color)`,
			rich,
		);
		expect(result).toMatchObject({ ok: true });
		expect(lines).toEqual(['TrueTrueTrue']);
		expect(getCell(ws, 0, 0)?.richText).toMatchObject([
			{ text: 'hello', font: { name: 'Arial', bold: true, color: { rgb: 'FFFF0000' } } },
			{ text: ' world', font: { name: 'Arial', size: 14, bold: true } },
		]);
		session.undo();
		expect(bold(getCell(ws, 0, 0)?.richText)).toEqual(['hello:b', ' world:-']);
	});

	it('clears the only flag on an explicit run without inheriting cell italics on reopen', async () => {
		const { result, workbook } = await run('Range("A1").Font.Bold = False', (session) => {
			session.setCellValue(0, 0, 0, 'AB');
			const at = { row: 0, col: 0 };
			session.applyStyle(0, [{ start: at, end: at }], { font: { bold: true, italic: true } });
			session.setCellRichText(0, 0, 0, [{ text: 'A' }, { text: 'B', font: { bold: true } }]);
		});
		expect(result).toMatchObject({ ok: true });
		const reopened = await loadXlsx(await saveXlsx(workbook));
		const cell = getCell(reopened.sheets[0]!, 0, 0)!;
		expect(styleAt(reopened, cell.styleId).font.italic).toBe(true);
		expect(cell.richText).toEqual([{ text: 'A' }, { text: 'B', font: { size: 11 } }]);
	});
});
