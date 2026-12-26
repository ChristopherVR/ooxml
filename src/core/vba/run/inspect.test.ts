import { afterEach, expect, it } from 'vitest';
import type { VbaDebugMember, VbaEvaluation } from './debug';
import type { VbaRunModule } from './protocol';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const boxClass = `Public Label As String
Public Count As Long`;

const mainModule = `Type Point
 X As Long
 Y As Long
End Type
Private counter As Long
Function Work() As String
 Dim n As Long
 Dim arr(1 To 3) As Long
 Dim grid(0 To 1, 0 To 1) As Long
 Dim big(1 To 150) As Long
 Dim pt As Point
 Dim box As Box
 Dim emptyObj As Box
 Dim longText As String
 counter = 10
 Other.SharedVal = 20
 n = 5
 arr(1) = 11: arr(2) = 22: arr(3) = 33
 grid(0, 0) = 1: grid(1, 0) = 2: grid(0, 1) = 3: grid(1, 1) = 4
 big(1) = 7: big(150) = 9
 pt.X = 3: pt.Y = 4
 Set box = New Box
 box.Label = "init"
 box.Count = 2
 longText = String(300, "z")
 Inner n
 Work = CStr(counter) & "|" & CStr(n) & "|" & CStr(arr(1)) & "|" & CStr(pt.X) & "|" & box.Label & "|" & TypeName(emptyObj)
End Function
Private Sub Inner(ByRef value As Long)
 Dim localVal As Long
 localVal = value + 1
 Stop
 value = localVal
End Sub`;

const otherModule = `Public SharedVal As Long`;

const modules: readonly VbaRunModule[] = [
	{ name: 'Box', kind: 'class', source: boxClass },
	{ name: 'Main', kind: 'standard', source: mainModule },
	{ name: 'Other', kind: 'standard', source: otherModule },
];

let runner: VbaRunner;
afterEach(() => runner?.dispose());

async function runPaused(onPause: () => Promise<void>) {
	let failure: unknown;
	runner = new VbaRunner({
		start: channel,
		async onPause() {
			try {
				await onPause();
			} catch (error) {
				failure = error;
			}
			return 'continue' as const;
		},
	});
	const loaded = await runner.load({ modules });
	expect(loaded.diagnostics).toEqual([]);
	expect(loaded.debugger).toBe(true);
	expect(loaded.inspect).toBe(true);
	const result = await runner.run('Main.Work', [], {});
	if (failure) throw failure;
	return result;
}

it('expands objects, arrays and UDTs via inspectVariables across stack frames', async () => {
	let innerVars: readonly VbaDebugMember[] | undefined;
	let outerVars: readonly VbaDebugMember[] | undefined;
	const result = await runPaused(async () => {
		innerVars = await runner.inspectVariables(0);
		outerVars = await runner.inspectVariables(1);
	});
	expect(result.ok).toBe(true);
	expect(innerVars).toEqual([
		{ name: 'value', vt: 3, value: 5, typeName: 'Long' },
		{ name: 'localVal', vt: 3, value: 6, typeName: 'Long' },
	]);
	const byName = new Map((outerVars ?? []).map((v) => [v.name, v]));

	expect(byName.get('n')).toEqual({ name: 'n', vt: 3, value: 5, typeName: 'Long' });
	expect(byName.get('arr')).toEqual({
		name: 'arr',
		vt: 8195,
		value: null,
		typeName: 'Long()',
		members: [
			{ name: '(1)', vt: 3, value: 11, typeName: 'Long' },
			{ name: '(2)', vt: 3, value: 22, typeName: 'Long' },
			{ name: '(3)', vt: 3, value: 33, typeName: 'Long' },
		],
	});
	expect(byName.get('grid')).toEqual({
		name: 'grid',
		vt: 8195,
		value: null,
		typeName: 'Long()',
		members: [
			{ name: '(0, 0)', vt: 3, value: 1, typeName: 'Long' },
			{ name: '(1, 0)', vt: 3, value: 2, typeName: 'Long' },
			{ name: '(0, 1)', vt: 3, value: 3, typeName: 'Long' },
			{ name: '(1, 1)', vt: 3, value: 4, typeName: 'Long' },
		],
	});
	const big = byName.get('big');
	expect(big?.vt).toBe(8195);
	expect(big?.members).toHaveLength(100);
	expect(big?.membersTruncated).toBe(true);
	expect(big?.members?.[0]).toEqual({ name: '(1)', vt: 3, value: 7, typeName: 'Long' });

	expect(byName.get('pt')).toEqual({
		name: 'pt',
		vt: 36,
		value: null,
		typeName: 'Point',
		members: [
			{ name: 'X', vt: 3, value: 3, typeName: 'Long' },
			{ name: 'Y', vt: 3, value: 4, typeName: 'Long' },
		],
	});
	expect(byName.get('box')).toEqual({
		name: 'box',
		vt: 9,
		value: null,
		typeName: 'Box',
		members: [
			{ name: 'Label', vt: 8, value: 'init', typeName: 'String' },
			{ name: 'Count', vt: 3, value: 2, typeName: 'Long' },
		],
	});
	expect(byName.get('emptyObj')).toEqual({
		name: 'emptyObj',
		vt: 9,
		value: null,
		typeName: 'Nothing',
	});
	expect(byName.get('longText')).toEqual({
		name: 'longText',
		vt: 8,
		value: 'z'.repeat(256),
		truncated: true,
		typeName: 'String',
	});
	// Outside a pause, inspectVariables returns undefined.
	expect(await runner.inspectVariables(0)).toBeUndefined();
});

it('edits suspended variables via assignPaused and observes new values after resuming', async () => {
	const outcomes: (VbaEvaluation | undefined)[] = [];
	let updatedOuter: readonly VbaDebugMember[] | undefined;
	const result = await runPaused(async () => {
		outcomes.push(
			await runner.assignPaused('localVal = 99', 0),
			await runner.assignPaused('counter = 500', 1),
			await runner.assignPaused('arr(1) = 42', 1),
			await runner.assignPaused('pt.X = 77', 1),
			await runner.assignPaused('box.Label = "edited"', 1),
			await runner.assignPaused('Set emptyObj = box', 1),
			await runner.assignPaused('localVal = 1 / 0', 0),
			await runner.assignPaused('localVal =', 0),
		);
		updatedOuter = await runner.inspectVariables(1);
	});
	expect(outcomes.slice(0, 6)).toEqual(
		Array(6).fill({ value: { vt: 0, value: null, typeName: 'Empty' } }),
	);
	expect(outcomes[6]).toMatchObject({ error: { reason: 'runtime', number: 11 } });
	expect(outcomes[7]).toMatchObject({ error: { reason: 'syntax' } });

	const byName = new Map((updatedOuter ?? []).map((v) => [v.name, v]));
	expect(byName.get('pt')?.members?.[0]?.value).toBe(77);
	expect(byName.get('box')?.members?.[0]?.value).toBe('edited');
	expect(byName.get('emptyObj')?.typeName).toBe('Box');

	expect(result).toMatchObject({
		ok: true,
		value: { t: 'string', v: '500|99|42|77|edited|Box' },
	});
	// Outside a pause, assignPaused returns undefined.
	expect(await runner.assignPaused('x = 1')).toBeUndefined();
});

it('evaluates module variables, arrays, objects and expressions in live paused frames', async () => {
	let liveResults: readonly VbaEvaluation[] | undefined;
	let innerLive: readonly VbaEvaluation[] | undefined;
	const result = await runPaused(async () => {
		innerLive = await runner.evaluate(['localVal * 10', 'counter + Other.SharedVal'], 0, {
			live: true,
		});
		liveResults = await runner.evaluate(
			[
				'counter',
				'Other.SharedVal',
				'arr(1) + arr(3)',
				'pt.X + pt.Y',
				'box.Label & ":" & CStr(box.Count)',
				'Len(longText)',
				'box',
				'pt',
				'arr',
				'1 / 0',
				'n =',
			],
			1,
			{ live: true },
		);
	});
	expect(result.ok).toBe(true);
	expect(innerLive).toEqual([
		{ value: { vt: 3, value: 60, typeName: 'Long' } },
		{ value: { vt: 3, value: 30, typeName: 'Long' } },
	]);
	expect(liveResults).toMatchObject([
		{ value: { vt: 3, value: 10, typeName: 'Long' } },
		{ value: { vt: 3, value: 20, typeName: 'Long' } },
		{ value: { vt: 3, value: 44, typeName: 'Long' } },
		{ value: { vt: 3, value: 7, typeName: 'Long' } },
		{ value: { vt: 8, value: 'init:2', typeName: 'String' } },
		{ value: { vt: 3, value: 300, typeName: 'Long' } },
		{
			value: {
				vt: 9,
				value: null,
				typeName: 'Box',
				members: [
					{ name: 'Label', vt: 8, value: 'init', typeName: 'String' },
					{ name: 'Count', vt: 3, value: 2, typeName: 'Long' },
				],
			},
		},
		{
			value: {
				vt: 36,
				value: null,
				typeName: 'Point',
				members: [
					{ name: 'X', vt: 3, value: 3, typeName: 'Long' },
					{ name: 'Y', vt: 3, value: 4, typeName: 'Long' },
				],
			},
		},
		{
			value: {
				vt: 8195,
				value: null,
				typeName: 'Long()',
				members: [
					{ name: '(1)', vt: 3, value: 11, typeName: 'Long' },
					{ name: '(2)', vt: 3, value: 22, typeName: 'Long' },
					{ name: '(3)', vt: 3, value: 33, typeName: 'Long' },
				],
			},
		},
		{ error: { reason: 'runtime', number: 11 } },
		{ error: { reason: 'syntax' } },
	]);
});

it('validates inspect, assign and live evaluate messages and rejects malformed or oversized payloads', () => {
	// Valid page messages
	expect(parsePageMessage({ type: 'inspect', id: 1, frame: 0 })).toEqual({
		type: 'inspect',
		id: 1,
		frame: 0,
	});
	expect(parsePageMessage({ type: 'assign', id: 2, frame: 3, statement: 'x = 1' })).toEqual({
		type: 'assign',
		id: 2,
		frame: 3,
		statement: 'x = 1',
	});
	expect(parsePageMessage({ type: 'evaluate', id: 3, frame: 0, code: ['x'], live: true })).toEqual({
		type: 'evaluate',
		id: 3,
		frame: 0,
		code: ['x'],
		live: true,
	});

	// Invalid page messages
	for (const bad of [
		{ type: 'inspect', id: 1, frame: 32 },
		{ type: 'inspect', id: -1, frame: 0 },
		{ type: 'assign', id: 1, frame: 32, statement: 'x = 1' },
		{ type: 'assign', id: 1, frame: 0, statement: 123 },
		{ type: 'assign', id: 1, frame: 0, statement: 'x'.repeat(8193) },
		{ type: 'evaluate', id: 1, frame: 0, code: ['x'], live: 'yes' },
	])
		expect(() => parsePageMessage(bad)).toThrow(VbaProtocolError);

	// Valid worker messages
	const member = {
		name: 'box',
		vt: 9,
		value: null,
		typeName: 'Box',
		members: [{ name: 'Count', vt: 3, value: 2, typeName: 'Long' }],
		membersTruncated: true,
	};
	expect(parseWorkerMessage({ type: 'inspected', id: 1, variables: [member] })).toEqual({
		type: 'inspected',
		id: 1,
		variables: [member],
	});
	expect(parseWorkerMessage({ type: 'assigned', id: 2 })).toEqual({ type: 'assigned', id: 2 });
	expect(
		parseWorkerMessage({
			type: 'assigned',
			id: 2,
			result: { value: { vt: 0, value: null, typeName: 'Empty' } },
		}),
	).toEqual({
		type: 'assigned',
		id: 2,
		result: { value: { vt: 0, value: null, typeName: 'Empty' } },
	});

	// Too-deep nesting (depth 5 exceeds MAX_INSPECT_DEPTH = 4)
	let deep: Record<string, unknown> = { name: 'leaf', vt: 3, value: 1 };
	for (let i = 0; i < 5; i++) deep = { name: `n${i}`, vt: 9, value: null, members: [deep] };

	const scalarItem = { name: 'x', vt: 3, value: 1 };
	for (const bad of [
		{ type: 'inspected', id: 1, variables: Array(257).fill(scalarItem) },
		{
			type: 'inspected',
			id: 1,
			variables: [{ name: 'a', vt: 8195, value: null, members: Array(101).fill(scalarItem) }],
		},
		{ type: 'inspected', id: 1, variables: [deep] },
		{ type: 'inspected', id: 1, variables: [{ name: 'o', vt: 9, value: {} }] },
		{ type: 'inspected', id: 1, variables: [{ name: 'o', vt: 9, value: null, truncated: true }] },
		{ type: 'inspected', id: 1, variables: [{ name: 'o', vt: 9, value: null, tailByte: 1 }] },
		{ type: 'inspected', id: 1, variables: [{ name: 'n', vt: 3, value: 1, members: [] }] },
		{
			type: 'inspected',
			id: 1,
			variables: [{ name: 'n', vt: 3, value: 1, membersTruncated: true }],
		},
		{ type: 'inspected', id: 1, variables: [{ name: 'bad', vt: 99, value: null }] },
		{ type: 'inspected', id: 1, variables: [{ name: 'bad', vt: 8192 + 99, value: null }] },
		{
			type: 'inspected',
			id: 1,
			variables: [{ name: 'x', vt: 3, value: 1, typeName: 'T'.repeat(129) }],
		},
		{ type: 'inspected', id: 1, variables: [{ name: 'x'.repeat(129), vt: 3, value: 1 }] },
		{ type: 'assigned', id: 2, result: {} },
		{ type: 'assigned', id: 2, result: { value: { vt: 9, value: {} } } },
	])
		expect(() => parseWorkerMessage(bad)).toThrow(VbaProtocolError);
});
