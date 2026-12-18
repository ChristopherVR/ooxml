import { afterEach, expect, it, vi } from 'vitest';
import type { VbaDebugCommand, VbaEvaluation } from './debug';
import { VbaHostObjects } from './host-objects';
import { VbaRunner, type VbaRunnerOptions } from './runner';
import { channel } from './test-channel';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const main = `Option Compare Text
Private Const Tax = 0.5
Private calls As Long
Enum Color
 Red = 4
End Enum
Function Touch() As Long
 calls = calls + 1
 Debug.Print "touched"
 Touch = calls
End Function
Sub Work()
 Const Local = 3 + Base
 Dim n As Integer, price As Currency, word As String, long_text As String
 Dim Left As Object, list(2) As Long, when_ As Date, exact As Variant
 n = 32767
 price = 42.01@
 word = "Ab"
 long_text = String(300, "x")
 when_ = #1/2/2020#
 exact = CDec("1.25")
 Inner n + 0&
 Debug.Print calls
End Sub
Private Sub Inner(ByVal n As Long)
 n = n + 1
End Sub`;
const other = `Public Const Base = 10
Public Const Hidden = Secret + 1
Private Const Secret = 6
Public total As Long
Public Function Right(s) As String
 Right = "mine"
End Function`;

let runner: VbaRunner;
afterEach(() => runner?.dispose());

async function paused(
	work: (
		values: (code: string | string[], frame?: number) => Promise<readonly VbaEvaluation[]>,
	) => Promise<unknown>,
	options: Partial<VbaRunnerOptions> = {},
) {
	const printed: string[] = [];
	let failure: unknown;
	runner = new VbaRunner({
		start: channel,
		debug: (text) => printed.push(text),
		async onPause() {
			try {
				await work(
					async (code, frame) => (await runner.evaluate([code].flat(), frame)) ?? [{} as never],
				);
			} catch (error) {
				failure = error;
			}
			return 'continue' as const;
		},
		...options,
	});
	const loaded = await runner.load({
		modules: [
			{ name: 'Main', kind: 'standard', source: main },
			{ name: 'Other', kind: 'standard', source: other },
		],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(loaded.evaluate).toBe(true);
	const result = await runner.run('Main.Work', [], {
		breakpoints: [{ module: 'Main', line: main.split('\n').indexOf(' n = n + 1') + 1 }],
	});
	if (failure) throw failure;
	return { result, printed };
}

it('evaluates expressions with values, types and constants of the selected frame', async () => {
	const { result, printed } = await paused(async (values) => {
		expect(await values(['n * 2', 'TypeName(n)'])).toEqual([
			{ value: { vt: 3, value: 65534 } },
			{ value: { vt: 8, value: 'Long' } },
		]);
		const at = (code: string) => values(code, 1).then(([r]) => r?.value?.value ?? r?.error);
		expect(await at('n')).toBe(32767);
		expect(await at('price + 1')).toBe('43.0100');
		expect(await at('exact * 2')).toBe('2.50');
		expect(await at('Year(when_)')).toBe(2020);
		// Option Compare, module, enum, local and other modules' constants.
		expect(await at('word = "aB" And n > 5')).toBe(true);
		expect(await at('Tax * 2 + Red + Color.Red')).toBe(9);
		expect(await at('Local + Hidden')).toBe(13 + 7);
		expect(await at("Len(word) ' note")).toBe(2);
		expect(await at('String(300, "y")')).toBe('y'.repeat(256));
	});
	expect(result.ok).toBe(true);
	expect(printed.join('').trim()).toBe('0');
});

it('refuses what the copy does not have, and never calls a procedure', async () => {
	const { result, printed } = await paused(async (values) => {
		const error = (code: string) => values(code, 1).then(([r]) => r?.error);
		for (const name of ['Touch', 'calls', 'total', 'Left', 'list', 'long_text', 'Err', 'Rnd', 'Me'])
			expect(await error(`${name}`), name).toEqual({ reason: 'name', name });
		expect(await error('Touch() + 1')).toEqual({ reason: 'name', name: 'Touch' });
		expect(await error('Left("abc", 1)')).toEqual({ reason: 'name', name: 'Left' });
		expect(await error('Right("abc", 1)')).toEqual({ reason: 'name', name: 'Right' });
		expect(await error('Main.calls')).toEqual({ reason: 'name', name: 'Main.calls' });
		expect(await error('nothingHere')).toEqual({ reason: 'name', name: 'nothingHere' });
		expect(await error('n / 0')).toEqual({
			reason: 'runtime',
			number: 11,
			description: 'Division by zero',
		});
		for (const code of ['MsgBox("x")', 'Shell("x")', 'CreateObject("Excel.Application")'])
			expect(await error(code), code).toMatchObject({ reason: 'runtime' });
		for (const code of ['', 'n: n', 'n\nEnd Function\nSub X()', 'n =', 'n _'])
			expect(await error(code), code).toMatchObject({ reason: 'syntax' });
		expect(await error('Array(1, 2)')).toEqual({ reason: 'type' });
		expect(await error('('.repeat(4000) + 'n' + ')'.repeat(4000))).toMatchObject({
			reason: 'syntax',
		});
	});
	expect(result.ok).toBe(true);
	expect(printed.join('').trim()).toBe('0');
});

it('reaches no host object', async () => {
	const objects = new VbaHostObjects();
	const get = vi.fn(() => ({ t: 'long' as const, v: 1 }));
	objects.defineClass({ name: 'App', members: [{ name: 'Count', get: true }] });
	const app = objects.add('App', { get });
	let results: unknown;
	runner = new VbaRunner({
		start: channel,
		objects,
		async onPause() {
			results = await runner.evaluate(['Count', 'App.Count']);
			return 'continue' as const;
		},
	});
	await runner.load({
		modules: [{ name: 'Main', kind: 'standard', source: 'Sub Work()\nDebug.Print 1\nEnd Sub' }],
		globals: [{ name: 'App', object: app }],
		globalObject: app,
	});
	expect((await runner.run('Work', [], { breakOnEntry: true })).ok).toBe(true);
	expect(results).toEqual([
		{ error: { reason: 'name', name: 'Count' } },
		{ error: { reason: 'name', name: 'App' } },
	]);
	expect(get).not.toHaveBeenCalled();
});

it('prints compound and multi-line Immediate code in the paused frame, and refuses the rest', async () => {
	const printed: string[] = [];
	const answers: unknown[] = [];
	await paused(
		async () => {
			answers.push(
				await runner.print("?n + 1&; word\n' note\n  ? price * 2: Debug.Print Tax", 1),
				await runner.print('?n'),
				await runner.print('? 1\n? 1 / 0\n? 2'),
				await runner.print('? Touch()'),
				await runner.print('n = 5'),
				await runner.print('? n\nTouch'),
				await runner.print('? 1\nEnd Sub\nSub X()'),
				await runner.print('? ('),
				await runner.print('?'.repeat(9000)),
			);
		},
		{ debug: (text) => printed.push(text.trim().replace(/\s+/g, ' ')) },
	);
	expect(printed).toEqual(['32768 Ab', '84.02', '0.5', '32767', '1', '0']);
	const ok = { value: { vt: 0, value: null } };
	expect(answers).toMatchObject([
		ok,
		ok,
		{ error: { reason: 'runtime', number: 11 } },
		{ error: { reason: 'name', name: 'Touch' } },
		{ error: { reason: 'statement' } },
		{ error: { reason: 'statement' } },
		{ error: { reason: 'statement' } },
		{ error: { reason: 'syntax' } },
		{ error: { reason: 'syntax' } },
	]);
	// The run goes on from where it was.
	expect(await runner.print('?1')).toBeUndefined();
});

it('answers only during the pause it was asked in', async () => {
	let late: Promise<unknown> | undefined;
	const { result } = await paused(async () => {
		late = runner.evaluate(['n']);
	});
	expect(result.ok).toBe(true);
	expect(await late).toBeUndefined();
	expect(await runner.evaluate(['1'])).toBeUndefined();
});

it('stops a Worker that never answers an evaluation', async () => {
	const timers = new Map<number, { ms: number; run: () => void }>();
	let next = 1;
	let evaluation: Promise<unknown> | undefined;
	const inner = channel();
	runner = new VbaRunner({
		start: () => ({
			...inner,
			postMessage(message) {
				if (message.type !== 'evaluate') inner.postMessage(message);
			},
		}),
		timers: {
			now: () => 0,
			setTimeout: (run, ms) => (timers.set(next, { ms, run }), next++),
			clearTimeout: (handle) => void timers.delete(handle as number),
		},
		onPause: () =>
			new Promise<VbaDebugCommand>(() => {
				evaluation = runner.evaluate(['1']);
			}),
	});
	await runner.load({
		modules: [{ name: 'Main', kind: 'standard', source: 'Sub Work()\nDebug.Print 1\nEnd Sub' }],
	});
	const run = runner.run('Work', [], { breakOnEntry: true });
	const limit = () => [...timers.values()].find((t) => t.ms === 3000);
	await vi.waitFor(() => expect(limit()).toBeDefined(), { timeout: 5000 });
	limit()!.run();
	expect((await run).status).toBe('stopped');
	expect(await evaluation).toBeUndefined();
});

it('checks evaluation messages in both directions', () => {
	const ask = { type: 'evaluate', id: 1, frame: 0, code: ['n'] };
	expect(parsePageMessage(ask)).toEqual(ask);
	for (const bad of [
		{ frame: 32 },
		{ code: 'n' },
		{ code: Array(65).fill('n') },
		{ code: ['n'.repeat(8193)] },
	])
		expect(() => parsePageMessage({ ...ask, ...bad })).toThrow(VbaProtocolError);
	const answer = {
		type: 'evaluated',
		id: 1,
		results: [{ value: { vt: 3, value: 1 } }, { error: { reason: 'name', name: 'x' } }],
	};
	expect(parseWorkerMessage(answer)).toEqual(answer);
	for (const result of [{}, { value: { vt: 9, value: {} } }, { error: { reason: 'other' } }])
		expect(() => parseWorkerMessage({ ...answer, results: [result] })).toThrow(VbaProtocolError);
});
