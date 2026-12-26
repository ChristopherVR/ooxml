import { afterEach, describe, expect, it } from 'vitest';
import {
	createEditSession,
	createWorkbook,
	effectiveStyleId,
	styleAt,
	usedRange,
	type CellValue,
	type Workbook,
} from '../../xlsx/index';
import { excelHostExtras } from './excel/index';
import type { ExcelApplicationState } from './excel-events';
import type { ExcelLinkedBook } from './excel-linked';
import { VbaHostError, VbaHostObjects } from './host-objects';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

let runner: VbaRunner;
afterEach(() => runner?.dispose());

function book(sheets: string[], format: Workbook['format'] = 'xlsm') {
	const workbook = createWorkbook({ sheets });
	workbook.format = format;
	workbook.sheets.forEach((sheet, i) => (sheet.codeName = `Sheet${i + 1}`));
	return { workbook, edit: createEditSession(workbook) };
}

/** The reading half of a sheet port over a loaded workbook. */
function linkedBook(workbook: Workbook, isOpen: () => boolean): ExcelLinkedBook {
	const open = () => {
		if (!isOpen()) throw new VbaHostError(1004);
		return workbook;
	};
	const ports = workbook.sheets.map((sheet, i) => {
		const style = (row: number, col: number) =>
			styleAt(workbook, effectiveStyleId(sheet, row, col));
		return {
			identity: sheet,
			name: sheet.name,
			codeName: sheet.codeName!,
			index: i + 1,
			usedRange: () => usedRange(sheet),
			read: (row: number, col: number) => open().sheets[i]!.rows.get(row)?.get(col)?.value ?? null,
			formula: (row: number, col: number) => sheet.rows.get(row)?.get(col)?.formula,
			numberFormat: (row: number, col: number) => style(row, col).numFmt ?? 'General',
			cellStyle: (row: number, col: number) => ({
				style: style(row, col),
				defaultFont: styleAt(workbook, 0).font,
				theme: workbook.theme,
			}),
			richText: () => ({ text: 'tools' }),
		};
	});
	return {
		name: () => 'Tools.xlsm',
		sheets: () => (open(), ports),
		activeSheet: () => 0,
		names: () => workbook.definedNames,
		isAddin: () => workbook.format === 'xlam',
	};
}

/**
 * Budget.xlsm is on screen (sheets Front and Data, A1 of Data selected). Tools.xlsm holds the
 * project, with a sheet of the same name and code name as one of Budget's.
 */
async function setup(
	code: string,
	{
		sheet = '',
		format,
		thisWorkbook = '',
	}: Partial<Record<'sheet' | 'thisWorkbook', string>> & {
		format?: Workbook['format'];
	} = {},
) {
	const budget = book(['Front', 'Data']);
	budget.edit.setCellInput(1, 0, 0, '5');
	budget.edit.setCellInput(1, 1, 0, '7');
	budget.workbook.definedNames.push({ name: 'Rate', formula: 'Data!$A$1' });
	const tools = book(['Data', 'Rates'], format);
	tools.edit.setCellInput(0, 0, 0, 'tools');
	tools.edit.setCellInput(1, 0, 0, '10');
	tools.edit.setCellInput(1, 1, 0, '=A1*2');
	tools.workbook.definedNames.push({ name: 'Rate', formula: 'Rates!$A$2' });
	const before = JSON.stringify(
		tools.workbook.sheets.map((s) => [...s.rows].map(([r, c]) => [r, [...c]])),
	);

	const state = { open: true, evaluated: [] as string[], raised: [] as string[] };
	const objects = new VbaHostObjects();
	const sheets = budget.workbook.sheets.map((s, i): VbaWorksheetPort => ({
		identity: s,
		name: s.name,
		codeName: s.codeName!,
		index: i + 1,
		read: (row, col) => s.rows.get(row)?.get(col)?.value ?? null,
		write: (range, values) =>
			void budget.edit.setRangeValues(i, range.start, values as CellValue[][]),
		applyStyle: (range, patch) => budget.edit.applyStyle(i, [range], patch),
		cellStyle: (row, col) => ({
			style: styleAt(budget.workbook, effectiveStyleId(s, row, col)),
			defaultFont: styleAt(budget.workbook, 0).font,
			theme: budget.workbook.theme,
		}),
	}));
	const host = excelVbaHost({
		name: () => 'Budget.xlsm',
		readOnly: () => false,
		sheets: () => sheets.map((s) => ({ ...s })),
		activeSheet: () => 1,
		names: () => budget.workbook.definedNames,
		selection: () => ({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }),
		extras: excelHostExtras,
		evaluate: (formula) => {
			state.evaluated.push(formula);
			return budget.edit.calc.evaluateArray(formula, { sheet: 1, row: 0, col: 0 });
		},
		linked: linkedBook(tools.workbook, () => state.open),
	})(objects);
	const lines: string[] = [];
	runner = new VbaRunner({ start: channel, objects, debug: (s) => lines.push(s.trim()) });
	const documents = [
		['ThisWorkbook', 'Workbook', thisWorkbook],
		['Sheet1', 'Worksheet', sheet],
		['Sheet2', 'Worksheet', ''],
	] as const;
	const loaded = await runner.load({
		...host,
		documentObjects: documents.map(([module, cls]) => ({
			module,
			object: host.documentObject!(module, cls)!,
		})),
		modules: [
			...documents.map(([name, , source]) => ({ name, kind: 'document' as const, source })),
			{ name: 'Main', kind: 'standard', source: `Sub Go()\n${code}\nEnd Sub` },
		],
	});
	expect(loaded.diagnostics).toEqual([]);
	const cell = (index: number, row: number, col: number) =>
		budget.workbook.sheets[index]!.rows.get(row)?.get(col)?.value ?? null;
	return {
		state,
		lines,
		cell,
		budget,
		host,
		run: () => runner.run('Go'),
		unchanged: () =>
			expect(
				JSON.stringify(tools.workbook.sheets.map((s) => [...s.rows].map(([r, c]) => [r, [...c]]))),
			).toBe(before),
	};
}

describe('a macro of a linked workbook', () => {
	it('tells ThisWorkbook from the workbook on screen as Excel does', async () => {
		const { run, lines } = await setup(`Debug.Print ThisWorkbook.Name & " " & ActiveWorkbook.Name
Debug.Print Application.ThisWorkbook Is ThisWorkbook
Debug.Print ActiveSheet.Name & " " & ActiveSheet.Parent.Name
Debug.Print Range("A1").Value & " " & Cells(2, 1).Value & " " & Selection.Address(External:=True)
Debug.Print ThisWorkbook.Worksheets("Data").Range("A1").Value & " " & Sheet1.Range("A1").Value
Debug.Print Sheet2.Range("A2").Value & " " & Sheet2.Range("A2").Formula & " " & Sheet2.Parent.Name
Debug.Print Range("Rate").Value & " " & ThisWorkbook.Names("Rate").RefersToRange.Value
Debug.Print Sheet2.Range("Rate").Address(External:=True)
Debug.Print ThisWorkbook.ReadOnly & " " & ActiveWorkbook.ReadOnly
Debug.Print Workbooks.Count & " " & Workbooks(2).Name & " " & Workbooks("budget.xlsm").Sheets(1).Name`);
		expect(await run()).toMatchObject({ ok: true });
		expect(lines).toEqual([
			'Tools.xlsm Budget.xlsm',
			'True',
			'Data Budget.xlsm',
			'5 7 [Budget.xlsm]Data!$A$1',
			'tools tools',
			'20 =A1*2 Tools.xlsm',
			'5 20',
			'[Tools.xlsm]Rates!$A$2',
			'True False',
			'2 Tools.xlsm Front',
		]);
	});

	it('changes the workbook on screen through its own ports, from values of the linked one', async () => {
		const { run, cell, unchanged } = await setup(`Range("B1").Value = Sheet2.Range("A2").Value
ActiveSheet.Range("B2:B3").Value = ThisWorkbook.Sheets("Rates").Range("A1:A2").Value
Workbooks("Budget.xlsm").Worksheets("Front").Range("A1").Value = "done"
Range("B1").Font.Bold = True`);
		expect(await run()).toMatchObject({ ok: true });
		expect([cell(1, 0, 1), cell(1, 1, 1), cell(1, 2, 1), cell(0, 0, 0)]).toEqual([
			20,
			10,
			20,
			'done',
		]);
		unchanged();
	});

	it.each([
		'Sheet1.Range("A1").Value = 1',
		'ThisWorkbook.Worksheets(1).Cells(1, 1) = 1',
		'Sheet1.Range("A1").Formula = "=1"',
		'Sheet1.Range("A1").ClearContents',
		'Sheet1.Range("A1").ClearFormats',
		'Sheet1.Range("A1").Font.Bold = True',
		'Sheet1.Range("A1").Interior.Color = 255',
		'Sheet1.Range("A1").NumberFormat = "0"',
		'Sheet1.Range("A1:B1").Merge',
		'Sheet1.Range("A1").Characters(1, 2).Font.Bold = True',
		'Sheet1.Range("A1").Select',
		'Sheet1.Activate',
		'Sheet1.Name = "Other"',
		'Sheet1.Visible = False',
		'Union(Sheet1.Range("A1"), Sheet1.Range("B2")).Value = 1',
		'WorksheetFunction.Index(Sheet1.Range("A1:B2"), 1, 1).Value = 1',
		'Union(Sheet1.Range("A1"), Range("A1")).Value = 1',
	])('refuses to change the linked workbook: %s', async (statement) => {
		const { run, unchanged, cell } = await setup(statement);
		expect(await run()).toMatchObject({ ok: false, error: { number: 1004 } });
		unchanged();
		expect([cell(1, 0, 0), cell(0, 0, 0)]).toEqual([5, null]);
	});

	it('never evaluates a linked range as a sheet of the same name on screen', async () => {
		const { run, lines, state } = await setup(`Debug.Print WorksheetFunction.SumSq(Range("A1:A2"))
Debug.Print WorksheetFunction.Sum(Sheet2.Range("A1:A2"), Range("A1"))
On Error Resume Next
Debug.Print WorksheetFunction.SumSq(Sheet1.Range("A1:A2"))
Debug.Print Err.Number
Err.Clear
Debug.Print WorksheetFunction.SumSq(Range("A1"), Sheet2.Range("A1"))
Debug.Print Err.Number`);
		expect(await run()).toMatchObject({ ok: true });
		// Sum reads its cells itself; the others need the engine of the one workbook.
		expect(lines).toEqual(['74', '35', '438', '1004']);
		expect(state.evaluated).toEqual(['SUMSQ(Data!A1:A2)']);
	});

	it('raises no events of the linked workbook for changes on screen', async () => {
		const handlers = 'Private Sub Worksheet_Change(ByVal T As Range)\nDebug.Print "sheet"\nEnd Sub';
		const all =
			'Private Sub Workbook_SheetChange(ByVal S As Object, ByVal T As Range)\nDebug.Print "book"\nEnd Sub\n' +
			'Private Sub Workbook_BeforeSave(ByVal A As Boolean, C As Boolean)\nDebug.Print "save"\nEnd Sub';
		const { run, lines, host, budget } = await setup('Range("A1").Value = 2', {
			sheet: handlers,
			thisWorkbook: all,
		});
		expect(await run()).toMatchObject({ ok: true });
		expect(lines).toEqual([]);
		expect(host.workbookEvents!({ kind: 'BeforeSave', saveAsUI: false })).toEqual([]);
		const areas = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }];
		expect(
			host.worksheetEvents!({ kind: 'Change', sheet: budget.workbook.sheets[1]!, areas }),
		).toEqual([]);
	});

	it('is not among Workbooks as an add-in, and passes on a refusal once released', async () => {
		const { run, lines, state } = await setup(
			`Debug.Print Workbooks.Count & " " & ThisWorkbook.IsAddin & " " & Sheet1.Range("A1").Value`,
			{ format: 'xlam' },
		);
		expect(await run()).toMatchObject({ ok: true });
		expect(lines).toEqual(['1 True tools']);
		state.open = false;
		expect(await run()).toMatchObject({ ok: false, error: { number: 1004 } });
	});

	it('never reaches the writers of a port that a caller hands over by mistake', async () => {
		const objects = new VbaHostObjects();
		const written: string[] = [];
		const sheet = {
			name: 'Data',
			codeName: 'Sheet1',
			read: () => null,
			activate: () => void written.push('activate'),
			write: () => void written.push('write'),
		};
		const host = excelVbaHost({
			name: () => 'Budget.xlsm',
			readOnly: () => false,
			sheets: () => [],
			activeSheet: () => 0,
			linked: { name: () => 'Tools.xlsm', sheets: () => [sheet], activeSheet: () => 0 },
		})(objects);
		const owner = host.documentObject!('Sheet1', 'Worksheet')!;
		await expect(
			objects.dispatch({ object: owner.id!, op: 'call', member: 'Activate', args: [] }),
		).rejects.toMatchObject({ number: 1004 });
		expect(written).toEqual([]);
	});
});

describe('one Application for several projects', () => {
	/** A host over one blank sheet whose Change handler reports the cells. */
	async function project(
		application: ExcelApplicationState,
		code: string,
		settle?: () => Promise<void> | undefined,
		allowed?: () => boolean,
	) {
		const { workbook, edit } = book(['Data']);
		const sheet = workbook.sheets[0]!;
		const objects = new VbaHostObjects();
		const host = excelVbaHost({
			name: () => 'Budget.xlsm',
			readOnly: () => false,
			sheets: () => [
				{
					identity: sheet,
					name: sheet.name,
					codeName: 'Sheet1',
					index: 1,
					read: (row, col) => sheet.rows.get(row)?.get(col)?.value ?? null,
					write: (range, values) =>
						void edit.setRangeValues(0, range.start, values as CellValue[][]),
				},
			],
			activeSheet: () => 0,
			application,
		})(objects);
		const lines: string[] = [];
		const made = new VbaRunner({
			start: channel,
			objects,
			debug: (text) => lines.push(text.trim()),
			...(settle ? { settle } : {}),
			...(allowed ? { allowed } : {}),
		});
		stops.push(made);
		await made.load({
			...host,
			documentObjects: [{ module: 'Sheet1', object: host.documentObject!('Sheet1', 'Worksheet')! }],
			modules: [
				{
					name: 'Sheet1',
					kind: 'document',
					source: `Private Sub Worksheet_Change(ByVal Target As Range)
 Debug.Print "changed"
End Sub`,
				},
				{ name: 'Module1', kind: 'standard', source: code },
			],
		});
		const areas = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }];
		return {
			runner: made,
			sheet,
			lines,
			raised: () => host.worksheetEvents!({ kind: 'Change', sheet, areas }),
		};
	}
	const stops: VbaRunner[] = [];
	afterEach(() => {
		for (const each of stops.splice(0)) each.dispose();
	});

	it('shares EnableEvents, as Excel keeps it for all open workbooks', async () => {
		const application = { enableEvents: true };
		const code = `Sub Off()
 Application.EnableEvents = False
End Sub
Sub Show()
 Debug.Print Application.EnableEvents
End Sub`;
		const linked = await project(application, code);
		const caller = await project(application, code);
		expect(caller.raised()).toHaveLength(1);
		expect((await linked.runner.run('Off')).ok).toBe(true);
		expect(caller.raised()).toEqual([]);
		await caller.runner.run('Show');
		expect(caller.lines).toEqual(['False']);
	});

	it('goes on only once the handlers of another project have ended', async () => {
		const order: string[] = [];
		const { runner: made } = await project(
			{ enableEvents: false },
			`Sub Go()
 Range("A1").Value2 = 1
 Debug.Print "next"
End Sub`,
			async () => {
				order.push('start');
				await new Promise((resolve) => setTimeout(resolve, 5));
				order.push('end');
				throw new Error('A handler failed.');
			},
		);
		expect((await made.run('Go')).ok).toBe(true);
		expect(order.length).toBeGreaterThan(1);
		expect(order.filter((_, i) => i % 2 === 0).every((step) => step === 'start')).toBe(true);
	});

	it('writes nothing when it may no longer run once those handlers have ended', async () => {
		let allowed = true;
		let asked = 0;
		let handler: Promise<void> | undefined;
		const start = () => {
			handler = new Promise<void>((resolve) => setTimeout(resolve, 5)).then(() => {
				allowed = false;
				handler = undefined;
			});
		};
		const { runner: made, sheet } = await project(
			{ enableEvents: true },
			`Sub Go()
 Range("A1").Value2 = 1
End Sub`,
			() => handler,
			() => {
				// The first request reads the range, the second one writes to it.
				if (++asked === 2) start();
				return allowed;
			},
		);
		expect((await made.run('Go')).status).toBe('stopped');
		expect(sheet.rows.get(0)?.get(0)?.value ?? null).toBeNull();
	});
});
