import { afterEach, it, expect } from 'vitest';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { VbaHostObjects } from './host-objects';

let runner: VbaRunner;
afterEach(() => runner.dispose());

it('keeps the byte following complete UTF-16 characters across array, dictionary and host boundaries', async () => {
	const objects = new VbaHostObjects();
	objects.defineClass({
		name: 'RecordStore',
		members: [{ name: 'Echo', get: true, params: ['Input'], required: 1 }],
	});
	const record = objects.add('RecordStore', { get: async (_name, args) => args[0]! });
	runner = new VbaRunner({ start: channel, objects });
	const result = await runner.load({
		globals: [{ name: 'Store', object: record }],
		modules: [
			{
				name: 'Module1',
				kind: 'standard',
				source: `Option Explicit
Function Bytes() As Variant
 Dim keys As Object, leftText As String, rightText As String
 Set keys = CreateObject("Scripting.Dictionary")
 leftText = "AB" & ChrB(0)
 rightText = "CD" & ChrB(255)
 LSet leftText = "Y"
 RSet rightText = "X"
 keys.Add "K" & ChrB(0), leftText
 keys.Add "K" & ChrB(255), rightText
 Bytes = Store.Echo(keys.Items)
End Function`,
			},
		],
	});
	expect(result.diagnostics).toEqual([]);
	expect(await runner.run('Bytes')).toMatchObject({
		ok: true,
		value: {
			t: 'array',
			bounds: [[0, 1]],
			items: [
				{ t: 'string', v: 'Y ', tailByte: 0 },
				{ t: 'string', v: ' X', tailByte: 255 },
			],
		},
	});
});

it('passes named module storage ByRef to a late-bound VBA class but copies parentheses', async () => {
	runner = new VbaRunner({ start: channel });
	const loaded = await runner.load({
		modules: [
			{
				name: 'CalcWorker',
				kind: 'class',
				source: `Public Sub Bump(ByRef n As Long, Optional ByVal amount As Long = 2)
n = n + amount
End Sub`,
			},
			{ name: 'State', kind: 'standard', source: 'Public counter As Long' },
			{
				name: 'Main',
				kind: 'standard',
				source: `Public Function ValueAfter() As Long
Dim obj As Object
Set obj = New CalcWorker
State.counter = 1
obj.Bump amount:=4, n:=State.counter
obj.Bump n:=(State.counter)
ValueAfter = State.counter
End Function`,
			},
		],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(await runner.run('ValueAfter')).toMatchObject({ ok: true, value: { t: 'long', v: 5 } });
});
