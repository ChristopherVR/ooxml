import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { parsePageMessage } from './validate';

async function run(
	body: string,
	handler = 'Debug.Print Target.Address',
	readOnly = false,
	maxSteps = 5000,
) {
	const objects = new VbaHostObjects();
	const sheet: VbaWorksheetPort = {
		name: 'Sales',
		codeName: 'Sheet1',
		read: () => null,
		write: () => {},
		writeFormulas: () => {},
		clearContents: () => {},
		batch: (edit) => edit(),
		setNumberFormat: () => {},
	};
	const bindings = excelVbaHost({
		name: () => 'Events.xlsm',
		activeSheet: () => 0,
		readOnly: () => readOnly,
		sheets: () => [sheet],
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		start: channel,
		objects,
		limits: { maxSteps },
		debug: (t) => lines.push(t.trim()),
	});
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [
				{ name: 'Main', kind: 'standard', source: 'Sub Edit()\r\n' + body + '\r\nEnd Sub' },
				{
					name: 'Sheet1',
					kind: 'document',
					source:
						'Private Sub Worksheet_Change(ByVal Target As Range)\r\n' + handler + '\r\nEnd Sub',
				},
				{
					name: 'ThisWorkbook',
					kind: 'document',
					source:
						'Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)\r\nDebug.Print Sh.Name & Target.Address\r\nEnd Sub',
				},
			],
			documentObjects: [
				{ module: 'Sheet1', object: bindings.documentObject!('Sheet1', 'Worksheet')! },
				{ module: 'ThisWorkbook', object: bindings.documentObject!('ThisWorkbook', 'Workbook')! },
			],
		});
		expect(loaded.diagnostics).toEqual([]);
		return { result: await runner.run('Main.Edit'), lines };
	} finally {
		runner.dispose();
	}
}

it('dispatches one worksheet then workbook event with the edited range for each content edit', async () => {
	const { result, lines } = await run(
		[
			'Range("A1:B2").Value2 = 3',
			'Cells(3, 4) = 1',
			'Range("F6").Formula = "=1"',
			'Range("A1").ClearContents',
			'Range("D1").NumberFormat = "0.00"',
		].join('\r\n'),
	);
	expect(result).toMatchObject({ ok: true });
	expect(lines).toEqual([
		'$A$1:$B$2',
		'Sales$A$1:$B$2',
		'$D$3',
		'Sales$D$3',
		'$F$6',
		'Sales$F$6',
		'$A$1',
		'Sales$A$1',
	]);
});

it('runs both change handlers before the next VBA statement', async () => {
	const { result, lines } = await run('Range("A1") = 7\r\nDebug.Print "next"');
	expect(result.ok).toBe(true);
	expect(lines).toEqual(['$A$1', 'Sales$A$1', 'next']);
});

it('honours EnableEvents at edit time and suppresses nested writes', async () => {
	const { result, lines } = await run(
		'Application.EnableEvents = False\r\nRange("A1") = 1\r\nApplication.EnableEvents = True\r\nRange("B2") = 2',
		'If Application.EnableEvents Then Debug.Print Target.Address\r\nApplication.EnableEvents = False\r\nRange("C1") = 4\r\nApplication.EnableEvents = True',
	);
	expect(result).toMatchObject({ ok: true });
	expect(lines).toEqual(['$B$2', 'Sales$B$2']);
});

it('does not notify for a rejected edit', async () => {
	const { result, lines } = await run(
		'On Error Resume Next\r\nRange("A1").Value = 42',
		undefined,
		true,
	);
	expect(result.ok).toBe(true);
	expect(lines).toEqual([]);
});

it('reports a failed handler and stops the remaining events', async () => {
	const { result, lines } = await run('Range("A1") = 7', 'Err.Raise 5');
	expect(result).toMatchObject({ ok: false, error: { number: 5 } });
	expect(lines).toEqual([]);
});

it('combines multiple areas into one notification per handler', async () => {
	const { result, lines } = await run('Range("A1,B3").Value = 42');
	expect(result.ok).toBe(true);
	expect(lines).toEqual(['$A$1,$B$3', 'Sales$A$1,$B$3']);
});

it('stops repeated event writes under the original run budget', async () => {
	const { result } = await run('Range("A1") = 7', 'Range("B1") = 8', false, 16);
	expect(result).toMatchObject({ ok: false, status: 'limit' });
});

it('checks event names, values and batch limits in a reply', () => {
	const reply = { type: 'reply', call: 1, ok: true };
	const valid = { module: 'Sheet1', event: 'Change', args: [] };
	expect(parsePageMessage({ ...reply, events: [valid] })).toMatchObject({ events: [valid] });
	for (const events of [
		[{ ...valid, module: 'illegal.name' }],
		[{ ...valid, args: [null] }],
		Array(17).fill(valid),
	])
		expect(() => parsePageMessage({ ...reply, events })).toThrow();
});
