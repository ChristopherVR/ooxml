import { afterEach, expect, it } from 'vitest';
import type { VbaDebugCommand, VbaDebugPause, VbaDebugSettings } from './debug';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

const source = `Private calls As Long
Sub Work()
 Dim i As Long
 For i = 1 To 6
  Touch i
 Next
 i = 100
 Outer
 i = 101
 Debug.Print calls
End Sub
Sub Outer()
 Dim k As Long
 Touch 7
 k = 1
End Sub
Function Touch(ByVal n As Long) As Long
 calls = calls + 1
 Touch = n
End Function
Sub Deep(ByVal n As Long)
 If n > 0 Then Deep n - 1
 n = n + 1
End Sub
Sub Recurse()
 Deep 40
 calls = 0
End Sub
Sub Many()
 Dim i As Long
 For i = 1 To 3000
  calls = i
 Next
End Sub
Sub Typed()
 Dim text As String, number As Long
 text = "5"
 number = 5
 text = "6"
End Sub
Sub Nest(ByVal n As Long)
 If n = 0 Then calls = 9 Else Nest n - 1
 n = n + 1
End Sub
${[31, 32, 33, 34, 35].map((d) => `Sub Nest${d}()\n Nest ${d - 2}\nEnd Sub`).join('\n')}
Sub Endless()
 Do
  calls = 0
 Loop
End Sub`;
const lineOf = (text: string) => source.split('\n').indexOf(text) + 1;

let runner: VbaRunner;
afterEach(() => runner?.dispose());

async function trace(
	procedure: string,
	settings: VbaDebugSettings,
	commands: VbaDebugCommand[] = [],
) {
	const pauses: VbaDebugPause[] = [];
	const printed: string[] = [];
	runner = new VbaRunner({
		start: channel,
		debug: (text) => printed.push(text),
		onPause(pause) {
			pauses.push(pause);
			return commands.shift() ?? 'continue';
		},
	});
	await runner.load({ modules: [{ name: 'Main', kind: 'standard', source }] });
	const result = await runner.run(procedure, [], settings);
	return {
		result,
		pauses,
		at: pauses.map((p) => [p.reason, p.stack[0]!.line]),
		printed: printed.join('').trim(),
	};
}
const point = (text: string, condition: string) => ({
	module: 'main',
	line: lineOf(text),
	condition,
});

it('pauses only when the condition is True, and not for Null or False', async () => {
	const { pauses, result, printed } = await trace('Work', {
		breakpoints: [point('  Touch i', "i Mod 3 = 0 ' every third"), point(' k = 1', 'Null')],
	});
	expect(result.ok).toBe(true);
	expect(pauses.map((p) => p.stack[0]!.locals[0]?.value)).toEqual([3, 6]);
	expect(printed).toBe('7');
});

it('pauses with the reason when a condition fails, without calling a procedure', async () => {
	for (const [condition, error] of [
		['Deep(1) = 1', { reason: 'name', name: 'Deep' }],
		['1 / (n - 7)', { reason: 'runtime', number: 11 }],
		['"text"', { reason: 'runtime', number: 13 }],
		['n =', { reason: 'syntax' }],
	] as const) {
		const { pauses, printed } = await trace('Outer', {
			breakpoints: [point(' Touch = n', condition)],
		});
		expect(pauses, condition).toHaveLength(1);
		expect(pauses[0]).toMatchObject({ reason: 'breakpoint', conditionError: error });
		expect(printed).toBe('');
		runner.dispose();
	}
});

it('keeps a step in progress when a condition is False', async () => {
	const { at } = await trace(
		'Work',
		{
			breakpoints: [
				point(' i = 100', 'True'),
				point(' calls = calls + 1', 'False'),
				point(' k = 1', 'False'),
				point(' i = 101', 'False'),
			],
		},
		['stepOver', 'stepOver', 'stepOver', 'continue'],
	);
	expect(at).toEqual([
		['breakpoint', lineOf(' i = 100')],
		['step', lineOf(' Outer')],
		['step', lineOf(' i = 101')],
		['step', lineOf(' Debug.Print calls')],
	]);
});

it('steps into and out past a False condition', async () => {
	const { at } = await trace(
		'Outer',
		{ breakOnEntry: true, breakpoints: [point(' calls = calls + 1', 'False')] },
		['stepInto', 'stepOut', 'continue'],
	);
	expect(at).toEqual([
		['entry', lineOf(' Touch 7')],
		['step', lineOf(' calls = calls + 1')],
		['step', lineOf(' k = 1')],
	]);
});

it('reads typed variables and refuses a trailing continuation', async () => {
	const typed = await trace('Typed', { breakpoints: [point(' text = "6"', 'text = number')] });
	expect(typed.pauses).toHaveLength(1);
	expect(typed.pauses[0]).not.toHaveProperty('conditionError');
	runner.dispose();
	const swallowed = await trace('Typed', {
		breakpoints: [point(' text = "6"', "number = 5 ' five _")],
	});
	expect(swallowed.pauses[0]).toMatchObject({ conditionError: { reason: 'syntax' } });
});

it('steps out to the caller from any depth, also past the snapshot', async () => {
	for (const depth of [31, 32, 33, 34, 35]) {
		const { pauses } = await trace(
			`Nest${depth}`,
			{ breakpoints: [point(' If n = 0 Then calls = 9 Else Nest n - 1', 'n = 0')] },
			['stepOut'],
		);
		expect(pauses, String(depth)).toHaveLength(2);
		expect(pauses[0]!.stack).toHaveLength(Math.min(depth, 32));
		expect(pauses[1], String(depth)).toMatchObject({ reason: 'step' });
		expect(pauses[1]!.stack[0]!.locals, String(depth)).toMatchObject([{ name: 'n', value: 1 }]);
		runner.dispose();
	}
});

it('never misses a step over a stack deeper than the snapshot', async () => {
	const { at, result } = await trace(
		'Recurse',
		{ breakOnEntry: true, breakpoints: [point(' n = n + 1', 'n > 1000')] },
		['stepOver'],
	);
	expect(at[0]).toEqual(['entry', lineOf(' Deep 40')]);
	expect(at.length).toBeGreaterThan(1);
	expect(result.ok).toBe(true);
});

it('checks a condition on every pass of a loop, and a cancel still ends it', async () => {
	const { pauses } = await trace('Many', { breakpoints: [point('  calls = i', 'i = 3000')] });
	expect(pauses).toHaveLength(1);
	const loop = { breakpoints: [point('  calls = 0', 'False')] };
	const run = runner.run('Endless', [], loop);
	setTimeout(() => runner.cancel(), 50);
	expect((await run).status).toBe('cancel');
});
