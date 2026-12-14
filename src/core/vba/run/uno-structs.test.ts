import { describe, expect, it } from 'vitest';
import { plainBasicModule } from './basic-module';
import { VbaHostObjects } from './host-objects';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, header = '') {
	const runner = new VbaRunner({ start: channel });
	try {
		const source = [header, 'Function Main() As Variant', body, 'End Function'].join('\n');
		const loaded = await runner.load({ modules: [plainBasicModule('Report', source)] });
		expect(loaded.diagnostics).toEqual([]);
		return await runner.run('Main');
	} finally {
		runner.dispose();
	}
}

describe('worker-local Basic data structures', () => {
	it('constructs independent properties with typed fields and arrays', async () => {
		const result = await run(
			`Dim items(1) As New com.sun.star.beans.PropertyValue
Dim prop As Object
prop = New com.sun.star.beans.PropertyValue
items(0).Name = "Title"
items(0).Value = "Report"
items(0).Handle = -1
items(1).Name = 42
items(1).State = 2
prop.Value = 3.25
Main = items(0).Name & items(0).Handle & items(0).Value & "/" & items(1).Name & ":" & items(1).State & ":" & prop.Value`,
			'Option VBASupport 0\nOption Explicit',
		);
		expect(result).toMatchObject({
			ok: true,
			value: { t: 'string', v: 'Title-1Report/42:2:3.25' },
		});
	});

	it('supports CreateUnoStruct with constants and the Immediate accessor', async () => {
		const objects = new VbaHostObjects();
		objects.defineEnum({ ApprovalCode: 17 });
		const runner = new VbaRunner({ start: channel, objects });
		try {
			const loaded = await runner.load({
				modules: [
					plainBasicModule(
						'Report',
						`Option Explicit
Dim state As Object
Function Main() As String
 state = CreateUnoStruct("COM.SUN.STAR.BEANS.NAMEDVALUE")
 state.name = "Code"
 state.VALUE = ApprovalCode
 Main = state.Name & state.Value
End Function`,
					),
				],
			});
			expect(loaded.diagnostics).toEqual([]);
			expect(await runner.run('Main')).toMatchObject({
				ok: true,
				value: { t: 'string', v: 'Code17' },
			});
		} finally {
			runner.dispose();
		}
	});

	it('uses standalone addresses without changing a Calc host', async () => {
		expect(
			await run(
				`Dim a As com.sun.star.table.CellAddress
Dim b As com.sun.star.table.CellRangeAddress
a.Sheet = 2
a.Column = 3
a.Row = 65536
b.Sheet = a.Sheet
b.StartColumn = a.Column
b.StartRow = a.Row
b.EndColumn = 5
b.EndRow = a.Row + 1
Main = b.Sheet & ":" & b.StartColumn & ":" & b.StartRow & ":" & b.EndColumn & ":" & b.EndRow`,
				'Option Compatible',
			),
		).toMatchObject({ ok: true, value: { t: 'string', v: '2:3:65536:5:65537' } });
	});

	it('combines local points, sizes and rectangles', async () => {
		expect(
			await run(`Dim p As New com.sun.star.awt.Point, s As New com.sun.star.awt.Size
Dim box As New com.sun.star.awt.Rectangle
p.X = -25
p.Y = 2
s.Width = 65536
s.Height = 20
With box
 .X = p.X
 .Y = p.Y
 .Width = s.Width
 .Height = s.Height
End With
Main = box.X + box.Y + box.Width + box.Height`),
		).toMatchObject({ ok: true, value: { t: 'long', v: 65533 } });
	});

	it('keeps date and time component widths and UTC state', async () => {
		expect(
			await run(`Dim d As New com.sun.star.util.Date
Dim t As New com.sun.star.util.Time
Dim stamp As New com.sun.star.util.DateTime
d.Year = -20
d.Month = 12
d.Day = 31
t.Hours = 23
t.Minutes = 59
t.Seconds = 58
t.NanoSeconds = 4294967295#
t.IsUTC = True
stamp.Year = d.Year
stamp.Month = d.Month
stamp.Day = d.Day
stamp.Hours = t.Hours
stamp.Minutes = t.Minutes
stamp.Seconds = t.Seconds
stamp.NanoSeconds = t.NanoSeconds
stamp.IsUTC = t.IsUTC
Main = stamp.Year & "/" & stamp.Month & "/" & stamp.Day & " " & stamp.Hours & ":" & stamp.Minutes & ":" & stamp.Seconds & "." & stamp.NanoSeconds & " " & stamp.IsUTC`),
		).toMatchObject({ ok: true, value: { t: 'string', v: '-20/12/31 23:59:58.4294967295 True' } });
	});

	it.each([
		['x = CreateUnoStruct("com.sun.star.frame.Desktop")', 429],
		['x = CreateUnoStruct("other.beans.PropertyValue")', 429],
		['x = CreateUnoStruct("constructor")', 429],
		['x = CreateUnoStruct(42)', 13],
		['x = CreateUnoStruct("com.sun.star.awt.Size", 1)', 450],
		['x = New com.sun.star.frame.Desktop', 429],
		['x = New com.sun.star.beans.NamedValue: x.Other = 1', 438],
		['x = New com.sun.star.beans.NamedValue: Main = x.constructor', 438],
		['x = New com.sun.star.beans.NamedValue: Main = x.Name(1)', 450],
		['x = New com.sun.star.beans.NamedValue: x.Value = Array(1)', 13],
		['x = New com.sun.star.beans.NamedValue: x.Name = String(16385, "x")', 14],
		['x = New com.sun.star.beans.PropertyValue: x.State = 3', 5],
		['x = New com.sun.star.table.CellAddress: x.Sheet = 32768', 6],
		['x = New com.sun.star.util.Time: x.Hours = -1', 6],
		['x = New com.sun.star.util.Date: x.Day = 65536', 6],
		['x = New com.sun.star.util.Time: x.NanoSeconds = 4294967296#', 6],
		['Main = New com.sun.star.beans.NamedValue', 445],
	])('rejects %s', async (body, number) => {
		expect(await run('Dim x As Object\n' + body)).toMatchObject({ ok: false, error: { number } });
	});

	it('shares a run budget between the two construction paths and resets on the next run', async () => {
		const runner = new VbaRunner({ start: channel });
		try {
			const source = `Sub Many()
 Dim i As Long, p As Object
 For i = 1 To 1024
  p = CreateUnoStruct("com.sun.star.awt.Point")
 Next
 p = New com.sun.star.awt.Point
End Sub
Function One() As Long
 Dim p As New com.sun.star.awt.Point
 One = p.X
End Function`;
			await runner.load({ modules: [plainBasicModule('Reports', source)] });
			expect(await runner.run('Many')).toMatchObject({ ok: false, error: { number: 7 } });
			expect(await runner.run('One')).toMatchObject({ ok: true, value: { t: 'long', v: 0 } });
		} finally {
			runner.dispose();
		}
	});

	it('limits cumulative text written across records', async () => {
		const result = await run(`Dim i As Long, item As Object, text As String
text = String(16384, "x")
For i = 1 To 65
 item = New com.sun.star.beans.NamedValue
 item.Value = text
Next`);
		expect(result).toMatchObject({ ok: false, error: { number: 14 } });
	});

	it('preserves an existing host global and refuses to export local records', async () => {
		const objects = new VbaHostObjects();
		objects.defineClass({
			name: 'Receiver',
			members: [
				{ name: 'Label', get: true },
				{ name: 'Send', call: true },
			],
		});
		let calls = 0;
		const receiver = objects.add('Receiver', {
			get: () => ({ t: 'string', v: 'host' }),
			call: () => {
				calls++;
				return undefined;
			},
		});
		const runner = new VbaRunner({ start: channel, objects });
		try {
			const source = `Option Explicit
Function Main() As String
 Main = CreateUnoStruct.Label
End Function
Sub Send()
 Dim item As New com.sun.star.beans.PropertyValue
 item.Name = "N"
 CreateUnoStruct.Send item
End Sub`;
			const loaded = await runner.load({
				modules: [plainBasicModule('Report', source)],
				globals: [{ name: 'createunostruct', object: receiver }],
			});
			expect(loaded.diagnostics).toEqual([]);
			expect(await runner.run('Main')).toMatchObject({
				ok: true,
				value: { t: 'string', v: 'host' },
			});
			expect(await runner.run('Send')).toMatchObject({ ok: false, error: { number: 445 } });
			expect(calls).toBe(0);
		} finally {
			runner.dispose();
		}
	});

	it('leaves ordinary VBA projects unchanged', async () => {
		const runner = new VbaRunner({ start: channel });
		try {
			const source =
				'Option Explicit\nSub Main()\n Dim x As Object\n Set x = CreateUnoStruct("com.sun.star.awt.Point")\nEnd Sub';
			const loaded = await runner.load({
				modules: [{ name: 'Regular', source, kind: 'standard' }],
			});
			expect(loaded.diagnostics.length).toBeGreaterThan(0);
			expect(await runner.run('Main')).toMatchObject({ ok: false, status: 'compile' });
		} finally {
			runner.dispose();
		}
	});
});
