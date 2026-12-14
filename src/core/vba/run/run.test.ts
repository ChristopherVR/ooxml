import { afterEach, describe, expect, it } from 'vitest';
import { channel } from './test-channel';
import { VbaHostError, VbaHostObjects } from './host-objects';
import { powerPointVbaHost, visioVbaHost } from './office-documents';
import { wordVbaHost } from './office-word';
import { excelVbaHost } from './office-excel';
import type { VbaRunModule } from './protocol';
import { VbaRunner, type VbaRunnerOptions, type VbaWorkerChannel } from './runner';
import type { VbaWireValue } from './wire';

const runners: VbaRunner[] = [];
afterEach(() => {
	for (const runner of runners.splice(0)) runner.dispose();
});

function runner(options: Partial<VbaRunnerOptions> = {}, started = { count: 0 }): VbaRunner {
	const created = new VbaRunner({ start: () => channel(started), ...options });
	runners.push(created);
	return created;
}

const std = (source: string, name = 'Module1'): VbaRunModule => ({
	name,
	kind: 'standard',
	source,
});
const str = (v: string): VbaWireValue => ({ t: 'string', v });
const CRLF = String.fromCharCode(13, 10);

function deferred<T>(): { promise: Promise<T>; resolve: (value: T) => void } {
	let resolve!: (value: T) => void;
	const promise = new Promise<T>((done) => {
		resolve = done;
	});
	return { promise, resolve };
}

describe('VbaRunner with the Worker session', () => {
	it('terminates a channel that starts after its session has closed', async () => {
		let terminated = false;
		const start = deferred<VbaWorkerChannel>();
		const r = runner({ start: () => start.promise });
		const load = r.load({ modules: [] });
		const queued = r.run('Main');
		const completion = Promise.allSettled([load, queued]);
		await Promise.resolve();
		r.dispose();
		start.resolve({
			postMessage: () => undefined,
			onMessage: () => () => undefined,
			terminate: () => {
				terminated = true;
			},
		});
		expect((await completion).map(({ status }) => status)).toEqual(['rejected', 'rejected']);
		expect(terminated).toBe(true);
	});

	it('enforces the wall deadline while a dialog is open', async () => {
		const prompt = deferred<AbortSignal>();
		const timers = new Map<number, () => void>();
		const r = runner({
			limits: { maxMillis: 1000, maxWallMillis: 10_000, graceMillis: 10 },
			timers: {
				now: () => 0,
				setTimeout: (callback, millis) => {
					timers.set(millis, callback);
					return millis;
				},
				clearTimeout: (millis) => {
					if (typeof millis === 'number') timers.delete(millis);
				},
			},
			ui: {
				msgBox: (_message, _buttons, _title, signal) => {
					prompt.resolve(signal);
					return new Promise((resolve) =>
						signal.addEventListener('abort', () => resolve(0), { once: true }),
					);
				},
				inputBox: () => null,
			},
		});
		await r.load({ modules: [std('Sub M()\r\nMsgBox "Wait"\r\nEnd Sub\r\n')] });
		const result = r.run('M');
		const signal = await prompt.promise;
		const wallTimeout = timers.get(10_010);
		if (!wallTimeout) throw new Error('The dialog paused the wall deadline');
		wallTimeout();
		expect(await result).toMatchObject({ status: 'stopped', ok: false });
		expect(signal.aborted).toBe(true);
	});

	it('loads, lists procedures and runs a function with arguments', async () => {
		const r = runner();
		const loaded = await r.load({
			modules: [
				std(
					'Public Function Twice(x As Long) As Long\r\nTwice = x * 2\r\nEnd Function\r\nSub Hello()\r\nEnd Sub\r\n',
				),
			],
		});
		expect(loaded.diagnostics).toEqual([]);
		expect(loaded.procedures.map((p) => [p.name, p.isMacro])).toEqual([
			['Twice', false],
			['Hello', true],
		]);
		const result = await r.run('Module1.Twice', [{ t: 'long', v: 21 }]);
		expect(result).toMatchObject({ status: 'completed', ok: true, value: { t: 'long', v: 42 } });
	});

	it('preserves the last byte of an odd-sized string on a worker round trip', async () => {
		const r = runner();
		await r.load({
			modules: [
				std('Function Echo(ByVal value As Variant) As Variant\r\nEcho = value\r\nEnd Function'),
			],
		});
		for (const tailByte of [0, 65, 255]) {
			const arg = { t: 'string' as const, v: 'Hi', tailByte };
			expect((await r.run('Echo', [arg])).value).toEqual(arg);
		}
	});

	it('reports compile errors as diagnostics with positions', async () => {
		const r = runner();
		const loaded = await r.load({ modules: [std('Sub Broken()\r\nIf Then\r\nEnd Sub\r\n')] });
		expect(loaded.diagnostics.length).toBeGreaterThan(0);
		expect(loaded.diagnostics[0]).toMatchObject({ module: 'Module1', severity: 'error', line: 2 });
		expect((await r.run('Broken')).status).toBe('compile');
	});

	it('sends Debug.Print, MsgBox and InputBox to the page', async () => {
		const printed: string[] = [];
		const asked: string[] = [];
		const r = runner({
			debug: (text) => printed.push(text),
			ui: {
				msgBox: (prompt, buttons) => (asked.push(`${prompt}:${buttons}`), 6),
				inputBox: (prompt, _title, def) => (asked.push(`${prompt}:${def}`), 'typed'),
			},
		});
		await r.load({
			modules: [
				std(
					'Function Ask() As String\r\nDim b As Integer\r\nb = MsgBox("Go?", vbYesNo)\r\nDebug.Print "button"; b\r\nAsk = InputBox("Name", "T", "x")\r\nEnd Function\r\n',
				),
			],
		});
		const result = await r.run('Ask');
		expect(result.value).toEqual(str('typed'));
		expect(asked).toEqual(['Go?:4', 'Name:x']);
		expect(printed.join('')).toMatch(/button\s*6/);
	});

	it('raises 445 for dialogs when the page has none', async () => {
		const r = runner();
		await r.load({ modules: [std('Sub M()\r\nMsgBox "x"\r\nEnd Sub\r\n')] });
		const result = await r.run('M');
		expect(result).toMatchObject({ status: 'runtime', error: { number: 445 } });
	});

	it('proxies host objects through the allow-listed surface', async () => {
		const objects = new VbaHostObjects();
		objects.defineClass({
			name: 'Sheet',
			defaultMember: 'Cell',
			members: [
				{ name: 'Name', get: true, let: true },
				{ name: 'Cell', get: true, let: true, params: ['Row'], required: 1 },
				{ name: 'Clear', call: true },
			],
		});
		const cells = new Map<number, VbaWireValue>();
		let name = 'Sheet1';
		let cleared = 0;
		const sheet = objects.add('Sheet', {
			get: (member, args) =>
				member === 'Name'
					? str(name)
					: (cells.get(Number((args[0] as { v: number }).v)) ?? { t: 'empty' }),
			let: (member, args, value) => {
				if (member === 'Name') name = (value as { v: string }).v;
				else cells.set(Number((args[0] as { v: number }).v), value);
			},
			call: () => {
				cleared++;
				return undefined;
			},
		});
		const r = runner({ objects });
		await r.load({
			modules: [
				std(
					'Function Go() As String\r\nSheet.Name = "Data"\r\nSheet.Cell(1) = 5\r\nSheet(2) = Sheet.Cell(1) + 1\r\nSheet.Clear\r\nGo = Sheet.Name & Sheet(2)\r\nEnd Function\r\nSub Bad()\r\nSheet.Delete\r\nEnd Sub\r\n',
				),
			],
			globals: [{ name: 'Sheet', object: sheet }],
		});
		expect((await r.run('Go')).value).toEqual(str('Data6'));
		expect(cleared).toBe(1);
		expect(await r.run('Bad')).toMatchObject({ status: 'runtime', error: { number: 438 } });
	});

	it('reads and edits bounded worksheet values through the Excel object model', async () => {
		const objects = new VbaHostObjects();
		let readOnly = false;
		const cells = [
			[11, 12],
			[21, 22],
		];
		const bindings = excelVbaHost({
			name: () => 'Ledger.xlsm',
			activeSheet: () => 0,
			readOnly: () => readOnly,
			sheets: () => [
				{
					name: 'Data',
					read: (row, column) => cells[row]?.[column] ?? null,
					write: (range, values) => {
						for (const [rowOffset, valuesRow] of values.entries()) {
							const row = cells[range.start.row + rowOffset];
							if (!row) throw Error('Unexpected row');
							for (const [colOffset, value] of valuesRow.entries()) {
								if (typeof value !== 'number') throw Error('Unexpected value');
								row[range.start.col + colOffset] = value;
							}
						}
					},
				},
			],
		})(objects);
		const r = runner({ objects });
		await r.load({
			...bindings,
			modules: [
				std(
					[
						'Function ReadData() As String',
						'Dim values As Variant',
						'values = ActiveWorkbook.Worksheets("data").Range("A1:B2").Value2',
						'ReadData = Range("A1").Address & ":" & values(2, 1) & ":" & Cells(1, 2).Value',
						'End Function',
						'Sub FillData()',
						'Range("A1:B2").Value2 = 9',
						'End Sub',
						'Sub WriteArray()',
						'Dim values(-1 To 0, 3 To 4) As Variant',
						'values(-1, 3) = 11: values(-1, 4) = 12',
						'values(0, 3) = 21: values(0, 4) = 22',
						'Range("A1:B2").Value2 = values',
						'End Sub',
						'Sub Oversized()',
						'Debug.Print Range("A1:XFD1048576").Count',
						'End Sub',
						'Function OversizedCount() As Double',
						'OversizedCount = Range("A1:XFD1048576").CountLarge',
						'End Function',
						'Sub OversizedValues()',
						'Dim values As Variant',
						'values = Range("A1:XFD1048576").Value2',
						'End Sub',
					].join(CRLF),
				),
			],
		});
		expect(await r.run('ReadData')).toMatchObject({ value: str('$A$1:21:12') });
		expect(await r.run('FillData')).toMatchObject({ status: 'completed' });
		expect(cells).toEqual([
			[9, 9],
			[9, 9],
		]);
		expect(await r.run('WriteArray')).toMatchObject({ status: 'completed' });
		expect(cells).toEqual([
			[11, 12],
			[21, 22],
		]);
		readOnly = true;
		expect(await r.run('FillData')).toMatchObject({ status: 'runtime', error: { number: 1004 } });
		// Range.Count overflows a Long as in Excel (run-time error 6); CountLarge gives the size.
		expect(await r.run('Oversized')).toMatchObject({ status: 'runtime', error: { number: 6 } });
		expect(await r.run('OversizedCount')).toMatchObject({
			value: { t: 'double', v: 16384 * 1048576 },
		});
		// Reading every value of a range that size stays refused.
		expect(await r.run('OversizedValues')).toMatchObject({
			status: 'runtime',
			error: { number: 1004 },
		});
	});

	it('reads named Word range arguments and replaces text through the document host', async () => {
		let text = 'First\rSecond\r';
		const objects = new VbaHostObjects();
		const bindings = wordVbaHost({
			name: () => 'Story.docm',
			text: () => text,
			replaceText: ({ start, end }, value) => {
				text = text.slice(0, start) + value + text.slice(end);
				return start + value.length;
			},
		})(objects);
		const r = runner({ objects });
		await r.load({
			...bindings,
			modules: [
				std(
					[
						'Function ChangeText() As String',
						'Dim part As Range',
						'Set part = ActiveDocument.Range(End:=5, Start:=0)',
						'part.Text = "New"',
						'ChangeText = part.Start & ":" & part.End & ":" & ActiveDocument.Paragraphs(2).Range.Text',
						'End Function',
						'Sub BadRange()',
						'Debug.Print ActiveDocument.Range(3, 2).Text',
						'End Sub',
					].join(CRLF),
				),
			],
		});
		expect(await r.run('ChangeText')).toMatchObject({ value: str('0:3:Second\r') });
		expect(text).toBe('New\rSecond\r');
		expect(await r.run('BadRange')).toMatchObject({ status: 'runtime', error: { number: 4608 } });
	});

	it('types Word paragraphs at the selection and keeps its insertion point and live ranges', async () => {
		let text = 'One\rTwo\rThree\r';
		let selection = { start: 0, end: 4 };
		const objects = new VbaHostObjects();
		const bindings = wordVbaHost({
			name: () => 'Story.docm',
			text: () => text,
			selection: () => selection,
			select: (next) => {
				selection = next;
			},
			replaceText: ({ start, end }, value) => {
				text = text.slice(0, start) + value + text.slice(end);
				return start + value.length;
			},
		})(objects);
		const r = runner({ objects });
		const result = await r.load({
			...bindings,
			modules: [
				std(
					[
						'Function Compose() As String',
						'Dim tail As Range',
						'Set tail = ActiveDocument.Paragraphs.Last.Range',
						'With Selection',
						'.TypeText Text:="Title"',
						'.TypeParagraph',
						'.TypeText "Body"',
						'End With',
						'Compose = Selection.Start & ":" & Selection.End & ":" & Selection.Paragraphs.First.Range.Text & tail.Start & ":" & tail.Text',
						'End Function',
						'Sub Prefix()',
						'Selection.SetRange 0, 5',
						'Options.ReplaceSelection = False',
						'If Not Application.Options.ReplaceSelection Then Selection.TypeText "A "',
						'End Sub',
						'Sub ReplaceAll()',
						'Application.Options.ReplaceSelection = True',
						'Selection.WholeStory',
						'Selection.TypeParagraph',
						'End Sub',
					].join(CRLF),
				),
			],
		});
		expect(result.diagnostics).toEqual([]);
		expect(await r.run('Compose')).toMatchObject({ value: str('10:10:Body\r15:Three\r') });
		expect(text).toBe('Title\rBody\rTwo\rThree\r');
		expect(await r.run('Prefix')).toMatchObject({ status: 'completed' });
		expect(text).toBe('A Title\rBody\rTwo\rThree\r');
		expect(selection).toEqual({ start: 2, end: 2 });
		expect(await r.run('ReplaceAll')).toMatchObject({ status: 'completed' });
		expect(text).toBe('\r\r');
		expect(selection).toEqual({ start: 1, end: 1 });
	});

	it('moves Word endpoints by characters and paragraphs and counts only touched paragraphs', async () => {
		let selection = { start: 1, end: 4 };
		const objects = new VbaHostObjects();
		const bindings = wordVbaHost({
			name: () => 'Story.docm',
			text: () => 'One\rTwo\rThree\r',
			selection: () => selection,
			select: (next) => {
				selection = next;
			},
		})(objects);
		const r = runner({ objects });
		const result = await r.load({
			...bindings,
			modules: [
				std(
					[
						'Function Walk() As String',
						'Dim part As Range, p As Paragraph, summary As String',
						'Set part = Selection.Range',
						'summary = part.Paragraphs.Count & ":" & part.MoveEnd(Count:=1, Unit:=wdCharacter)',
						'For Each p In part.Paragraphs',
						'summary = summary & p.Range.Text',
						'Next p',
						'summary = summary & part.MoveStart(wdParagraph) & ":" & part.Start & ":" & part.End',
						'part.MoveEnd wdParagraph, 99',
						'summary = summary & ":" & part.End & ":" & part.Move(wdCharacter, -99)',
						'Walk = summary & ":" & part.Start & ":" & part.End & ":" & Selection.Move(wdCharacter, 99)',
						'End Function',
						'Function Boundaries() As String',
						'Dim part As Range, summary As String',
						'Set part = Selection.Range',
						'part.WholeStory',
						'summary = part.Move(wdCharacter, 99) & ":" & part.Start',
						'Selection.End = -1',
						'Selection.Start = 99',
						'Selection.End = 99',
						'Boundaries = summary & ":" & Selection.Start & ":" & Selection.End',
						'End Function',
						'Sub BadUnit()',
						'Selection.MoveStart 999',
						'End Sub',
						'Sub BadIndex()',
						'Debug.Print Selection.Paragraphs(2).Range.Text',
						'End Sub',
						'Sub ReadOnly()',
						'Selection.TypeText "No"',
						'End Sub',
					].join(CRLF),
				),
			],
		});
		expect(result.diagnostics).toEqual([]);
		expect(await r.run('Walk')).toMatchObject({ value: str('1:1One\rTwo\r1:4:5:14:-5:0:0:10') });
		expect(selection).toEqual({ start: 13, end: 13 });
		for (const [macro, number] of [
			['BadUnit', 4608],
			['BadIndex', 5941],
			['ReadOnly', 70],
		] as const)
			expect(await r.run(macro)).toMatchObject({ status: 'runtime', error: { number } });
		expect(selection).toEqual({ start: 13, end: 13 });
		expect(await r.run('Boundaries')).toMatchObject({ value: str('1:13:13:14') });
	});

	it('preserves multi-unit Word characters and bounds paragraph enumeration', async () => {
		let text = 'A🔑e\u0301\r';
		const objects = new VbaHostObjects();
		const bindings = wordVbaHost({ name: () => 'Story.docm', text: () => text })(objects);
		const r = runner({ objects });
		await r.load({
			...bindings,
			modules: [
				std(
					[
						'Function Units() As String',
						'Dim part As Range',
						'Set part = ActiveDocument.Range(1, 1)',
						'part.MoveEnd wdCharacter, 2',
						'Units = ActiveDocument.Characters.Count & ":" & part.End & ":" & part.Characters.First.Text & ":" & part.Characters.Last.Text',
						'End Function',
						'Sub TooMany()',
						'Dim p As Paragraph',
						'For Each p In ActiveDocument.Content.Paragraphs',
						'Next p',
						'End Sub',
					].join(CRLF),
				),
			],
		});
		expect(await r.run('Units')).toMatchObject({ value: str('4:5:🔑:e\u0301') });
		text = 'A\r'.repeat(4097);
		expect(await r.run('TooMany')).toMatchObject({ status: 'runtime', error: { number: 7 } });
	});

	it.each([
		[
			'Word',
			wordVbaHost({ name: () => 'Story.docm', text: () => 'One paragraph' }),
			'Application.ActiveDocument.Content.Text',
			'One paragraph',
		],
		[
			'PowerPoint',
			powerPointVbaHost({
				name: () => 'Pitch.pptm',
				pages: () => [
					{
						id: 256,
						name: 'Intro',
						shapes: [{ name: 'Cover Heading', title: true, text: 'Good morning' }],
					},
				],
			}),
			'ActivePresentation.Slides.FindBySlideID(256).Shapes.Title.TextFrame.TextRange.Text',
			'Good morning',
		],
		[
			'Visio',
			visioVbaHost({
				name: () => 'Map.vsdm',
				activePage: () => 0,
				pages: () => [{ name: 'Overview', shapes: [{ name: 'City', text: 'Brisbane' }] }],
			}),
			'ActivePage.Shapes(1).Text',
			'Brisbane',
		],
	] as const)(
		'reads current %s content through the Worker',
		async (_product, host, expr, expected) => {
			const objects = new VbaHostObjects();
			const r = runner({ objects });
			await r.load({
				...host(objects),
				modules: [
					std(['Function Report() As String', 'Report = ' + expr, 'End Function'].join(CRLF)),
				],
			});
			expect(await r.run('Report')).toMatchObject({ value: str(expected) });
		},
	);

	it('turns handler errors into VBA errors', async () => {
		const objects = new VbaHostObjects();
		objects.defineClass({
			name: 'App',
			members: [
				{ name: 'Fail', call: true },
				{ name: 'Boom', call: true },
			],
		});
		const app = objects.add('App', {
			call: (member) => {
				if (member === 'Fail') throw new VbaHostError(1004, 'Application-defined error');
				throw new Error('secret internals');
			},
		});
		const r = runner({ objects });
		await r.load({
			modules: [
				std(
					'Function T() As String\r\nOn Error Resume Next\r\nApp.Fail\r\nT = Err.Number & ":" & Err.Description\r\nErr.Clear\r\nApp.Boom\r\nT = T & "|" & Err.Number & ":" & Err.Description\r\nEnd Function\r\n',
				),
			],
			globals: [{ name: 'App', object: app }],
		});
		expect((await r.run('T')).value).toEqual(
			str('1004:Application-defined error|440:Automation error'),
		);
	});

	it('fires document events and returns ByRef arguments', async () => {
		const objects = new VbaHostObjects();
		objects.defineClass({ name: 'Workbook', members: [{ name: 'Name', get: true }] });
		const book = objects.add('Workbook', { get: () => str('Book1') });
		const r = runner({ objects });
		await r.load({
			documentObjects: [{ module: 'ThisWorkbook', object: book }],
			modules: [
				{
					name: 'ThisWorkbook',
					kind: 'document',
					source:
						'Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\nCancel = True\r\nEnd Sub\r\n',
				},
			],
		});
		const result = await r.fireEvent('ThisWorkbook', 'BeforeClose', [{ t: 'boolean', v: false }]);
		expect(result.ok).toBe(true);
		expect(result.args).toEqual([{ t: 'boolean', v: true }]);
	});

	it('runs Immediate code against a fresh copy of the project', async () => {
		const printed: string[] = [];
		const r = runner({ debug: (text) => printed.push(text) });
		await r.load({
			modules: [std('Public Count As Long\r\nSub Bump()\r\nCount = Count + 1\r\nEnd Sub\r\n')],
		});
		await r.run('Bump');
		expect((await r.immediate('Bump\n?Count * 10')).ok).toBe(true);
		expect(printed.join('')).toMatch(/10/);
		expect((await r.immediate('End Sub\nSub X()')).status).toBe('compile');
	});

	it('keeps module state between runs until reset', async () => {
		const r = runner();
		await r.load({
			modules: [
				std(
					'Dim n As Long\r\nFunction Next1() As Long\r\nn = n + 1\r\nNext1 = n\r\nEnd Function\r\n',
				),
			],
		});
		await r.run('Next1');
		expect((await r.run('Next1')).value).toEqual({ t: 'long', v: 2 });
		await r.reset();
		expect((await r.run('Next1')).value).toEqual({ t: 'long', v: 1 });
	});

	it('stops a run past its step limit', async () => {
		const r = runner({ limits: { maxSteps: 10_000 } });
		await r.load({ modules: [std('Sub Spin()\r\nDo\r\nLoop\r\nEnd Sub\r\n')] });
		expect((await r.run('Spin')).status).toBe('limit');
	});

	it('stops a run past its compute time, not counting dialog waits', async () => {
		const r = runner({
			limits: { maxMillis: 150, graceMillis: 5000 },
			ui: {
				msgBox: () => new Promise((resolve) => setTimeout(() => resolve(1), 300)),
				inputBox: () => null,
			},
		});
		await r.load({
			modules: [
				std(
					'Function Wait() As Long\r\nWait = MsgBox("slow")\r\nEnd Function\r\nSub Spin()\r\nDo\r\nLoop\r\nEnd Sub\r\n',
				),
			],
		});
		expect(await r.run('Wait')).toMatchObject({ status: 'completed', value: { t: 'long', v: 1 } });
		expect(await r.run('Spin')).toMatchObject({ status: 'limit' });
	});

	it('cancels a running macro', async () => {
		const r = runner();
		await r.load({ modules: [std('Sub Spin()\r\nDo\r\nDoEvents\r\nLoop\r\nEnd Sub\r\n')] });
		const running = r.run('Spin');
		setTimeout(() => r.cancel(), 50);
		expect((await running).status).toBe('cancel');
	});

	it('stops a Worker that does not answer and starts another for the next run', async () => {
		const started = { count: 0 };
		let hang = true;
		const r = new VbaRunner({
			limits: { maxMillis: 50, graceMillis: 50 },
			start: () => {
				const real = channel(started);
				return {
					...real,
					postMessage(message) {
						if (hang && message.type === 'run') return;
						real.postMessage(message);
					},
				};
			},
		});
		runners.push(r);
		await r.load({ modules: [std('Function One() As Long\r\nOne = 1\r\nEnd Function\r\n')] });
		expect(await r.run('One')).toMatchObject({ status: 'stopped', ok: false });
		hang = false;
		expect(await r.run('One')).toMatchObject({ status: 'completed', value: { t: 'long', v: 1 } });
		expect(started.count).toBe(2);
	});

	it('stops a Worker that sends a malformed message', async () => {
		const started = { count: 0 };
		let first = true;
		const r = new VbaRunner({
			start: () => {
				const real = channel(started);
				return {
					...real,
					onMessage(listener) {
						return real.onMessage((data) => {
							const message = data as { type: string };
							if (message.type === 'result' && first) {
								first = false;
								listener({ type: 'result', id: 'x' });
							} else listener(data);
						});
					},
				};
			},
		});
		runners.push(r);
		await r.load({ modules: [std('Sub M()\r\nEnd Sub\r\n')] });
		expect(await r.run('M')).toMatchObject({ status: 'stopped' });
		expect(await r.run('M')).toMatchObject({ status: 'completed' });
	});

	it('refuses objects made by the macro on the way to the page', async () => {
		const objects = new VbaHostObjects();
		objects.defineClass({ name: 'App', members: [{ name: 'Take', call: true, params: ['X'] }] });
		const app = objects.add('App', { call: () => undefined });
		const r = runner({ objects });
		await r.load({
			modules: [std('Sub M()\r\nApp.Take New Collection\r\nEnd Sub\r\n')],
			globals: [{ name: 'App', object: app }],
		});
		expect(await r.run('M')).toMatchObject({ status: 'runtime', error: { number: 445 } });
	});

	it('refuses what would leave the sandbox', async () => {
		const r = runner();
		const bodies: Record<string, string> = {
			Dll: 'Debug.Print GetTickCount()',
			Launch: 'Shell "calc.exe"',
			WriteFile: 'Open "C:/x.txt" For Output As #1',
			Remove: 'Kill "C:/x.txt"',
			Com: 'Dim o: Set o = CreateObject("WScript.Shell")',
			Http: 'Dim o: Set o = CreateObject("MSXML2.XMLHTTP")',
			Files:
				'Dim o: Set o = CreateObject("Scripting.FileSystemObject"): o.CreateTextFile "C:/x.txt"',
			Registry: 'SaveSetting "a", "b", "c", "d"',
		};
		const source = [
			'Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long',
			...Object.entries(bodies).flatMap(([name, body]) => [`Sub ${name}()`, body, 'End Sub']),
		].join(CRLF);
		await r.load({ modules: [std(source)] });
		const numbers: Record<string, number | undefined> = {};
		for (const name of Object.keys(bodies)) {
			const result = await r.run(name);
			numbers[name] = result.error?.number;
			if (result.status === 'compile') throw new Error(result.error?.description);
		}
		expect(numbers).toEqual({
			Dll: 445,
			Launch: 445,
			WriteFile: 445,
			Remove: 445,
			Com: 429,
			Http: 429,
			Files: 445,
			Registry: 445,
		});
	});
});
