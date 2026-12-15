import { afterEach, expect, it, vi } from 'vitest';
import type { VbaDebugCommand, VbaDebugPause } from './debug';
import { VbaRunner, type VbaRunnerOptions } from './runner';
import { channel } from './test-channel';

const source = `Private runs As Long
Function Work() As Long
 Dim n As Long
 runs = runs + 1
 n = runs
 Add n
 Add n
 Work = n
End Function
Private Sub Add(ByRef value As Long)
 value = value + 1
 value = value + 2
End Sub
Sub Busy()
 Debug.Print "running"
 Do
 Loop
End Sub
Sub Inspect()
 Dim title As String
 Dim amount As Currency
 title = String(400, "a")
 amount = 42.01@
 Debug.Assert False
 Stop
End Sub`;
const program = { modules: [{ name: 'Main', kind: 'standard' as const, source }] };
let runner: VbaRunner;
async function setup(options: Partial<VbaRunnerOptions>) {
	runner = new VbaRunner({ start: channel, ...options });
	return runner.load(program);
}
afterEach(() => runner?.dispose());

it('preserves desktop Excel precision within expressions and rounds on a Double store', async () => {
	runner = new VbaRunner({ start: channel });
	const probe = `Function Precision() As String
 Dim a As Double, b As Double
 a = 9007199254740992#
 b = a + 1#
 Precision = CStr((a + 1#) - a) & "," & CStr(b - a)
End Function`;
	const loaded = await runner.load({
		modules: [{ name: 'Main', kind: 'standard', source: probe }],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect((await runner.run('Main.Precision')).value).toMatchObject({ v: '1,0' });
});

it('steps into calls, steps out and over, inspecting copies of ByRef locals', async () => {
	const trace: VbaDebugPause[] = [];
	const commands: VbaDebugCommand[] = [
		'stepInto',
		'stepInto',
		'stepInto',
		'stepInto',
		'stepOut',
		'stepOver',
		'continue',
	];
	expect(
		(
			await setup({
				onPause(pause) {
					trace.push(pause);
					return commands.shift() ?? 'stop';
				},
			})
		).debugger,
	).toBe(true);
	const result = await runner.run('Main.Work', [], { breakOnEntry: true });
	expect(result).toMatchObject({ ok: true, value: { t: 'long', v: 7 } });
	expect(trace.map((p) => [p.reason, ...p.stack.map((s) => s.line)])).toEqual([
		['entry', 4],
		['step', 5],
		['step', 6],
		['step', 11, 6],
		['step', 12, 6],
		['step', 7],
		['step', 8],
	]);
	expect(trace[4]?.stack[0]).toMatchObject({
		module: 'Main',
		procedure: 'Add',
		column: 2,
		locals: [{ name: 'value', vt: 3, value: 2 }],
	});
	expect(trace[3]?.stack[1]?.locals).toContainEqual({ name: 'n', vt: 3, value: 1 });
	expect(trace[4]?.stack[1]?.locals).toContainEqual({ name: 'n', vt: 3, value: 2 });
	expect((await runner.run('Work')).value).toEqual({ t: 'long', v: 8 });
	expect(trace).toHaveLength(7);
});

it('snapshots each call’s breakpoints without reloading the project or affecting ordinary runs', async () => {
	const positions: number[] = [];
	const started = { count: 0 };
	await setup({
		start: () => channel(started),
		onPause(p) {
			positions.push(p.stack[0]!.line);
			return 'continue';
		},
	});
	const points = [{ module: 'main', line: 12 }];
	const first = runner.run('Work', [], { breakpoints: points });
	points[0]!.line = 7;
	const second = runner.run('Work', [], { breakpoints: points });
	points.length = 0;
	expect((await first).value).toEqual({ t: 'long', v: 7 });
	expect((await second).value).toEqual({ t: 'long', v: 8 });
	expect((await runner.run('Work')).value).toEqual({ t: 'long', v: 9 });
	expect(positions).toEqual([12, 12, 7]);
	expect(started.count).toBe(1);
});

it('keeps Stop and Debug.Assert opt-in and bounds text locals', async () => {
	const pauses: VbaDebugPause[] = [];
	await setup({
		onPause(p) {
			pauses.push(p);
			return 'continue';
		},
	});
	expect((await runner.run('Inspect')).status).toBe('stop');
	expect(pauses).toHaveLength(0);
	expect((await runner.run('Inspect', [], {})).ok).toBe(true);
	expect(pauses.map((p) => p.reason)).toEqual(['assert', 'stop']);
	expect(pauses[0]?.stack[0]?.locals).toEqual([
		{ name: 'title', vt: 8, value: 'a'.repeat(256), truncated: true },
		{ name: 'amount', vt: 6, value: '42.0100' },
	]);
});

it('interrupts a running loop on demand, with no pending break on a later run', async () => {
	const trace: string[] = [];
	const requests: boolean[] = [];
	await setup({
		debug: () => requests.push(runner.pause()),
		onPause: ({ reason }) => {
			trace.push(reason);
			return 'stop';
		},
	});
	expect(runner.pause()).toBe(false);
	expect((await runner.run('Busy', [], {})).status).toBe('stop');
	expect(requests).toEqual([true]);
	expect(trace).toEqual(['pause']);
	expect(runner.pause()).toBe(false);
	expect((await runner.run('Work', [], {})).ok).toBe(true);
	expect(trace).toEqual(['pause']);
});

it('cancels a paused call, closes its UI and ignores a stale continue', async () => {
	let resume!: (value: VbaDebugCommand) => void;
	let signal!: AbortSignal;
	await setup({
		onPause: (_, s) =>
			new Promise<VbaDebugCommand>((resolve) => {
				signal = s;
				resume = resolve;
			}),
	});
	const running = runner.run('Work', [], { breakOnEntry: true });
	await vi.waitFor(() => expect(resume).toBeDefined(), { timeout: 5000 });
	expect(runner.pause()).toBe(false);
	runner.cancel();
	expect(signal.aborted).toBe(true);
	expect((await running).status).toBe('cancel');
	resume('continue');
	expect((await runner.run('Work')).value).toEqual({ t: 'long', v: 7 });
});

it('keeps a debugger wait out of compute time and inside the wall clock limit', async () => {
	let waiting = false;
	await setup({
		limits: { maxMillis: 150, maxWallMillis: 5000, graceMillis: 1000 },
		async onPause() {
			waiting = true;
			await new Promise((resolve) => setTimeout(resolve, 270));
			return 'continue' as const;
		},
	});
	expect((await runner.run('Work', [], { breakOnEntry: true })).ok).toBe(true);
	expect(waiting).toBe(true);
});

it('never executes a debug request as a regular macro on a legacy Worker', async () => {
	const onPause = vi.fn(() => 'continue' as const);
	const ran: string[] = [];
	const legacy = channel();
	const loaded = await setup({
		start: () => ({
			...legacy,
			postMessage(m) {
				ran.push(m.type);
				legacy.postMessage(m);
			},
			onMessage(listener) {
				return legacy.onMessage((message) => {
					const data = message as Record<string, unknown>;
					if (data.type === 'loaded') delete data.debugger;
					listener(data);
				});
			},
		}),
		onPause,
	});
	expect(loaded.debugger).toBeUndefined();
	await expect(runner.run('Work', [], { breakOnEntry: true })).rejects.toThrow(/support debugging/);
	expect(ran).toEqual(['load']);
	expect(onPause).not.toHaveBeenCalled();
	expect((await runner.run('Work')).value).toEqual({ t: 'long', v: 7 });
});

it('aborts a parked debugger at the wall deadline and reloads for the next run', async () => {
	const active = new Map<unknown, () => void>();
	let signal!: AbortSignal;
	const started = { count: 0 };
	await setup({
		start: () => channel(started),
		limits: { maxWallMillis: 2500, maxMillis: 2000, graceMillis: 500 },
		timers: {
			now: () => 0,
			setTimeout(fn, ms) {
				active.set(ms, fn);
				return ms;
			},
			clearTimeout(handle) {
				active.delete(handle);
			},
		},
		onPause(_pause, cancel) {
			signal = cancel;
			return new Promise<VbaDebugCommand>((resolve) =>
				cancel.addEventListener('abort', () => resolve('stop'), { once: true }),
			);
		},
	});
	const result = runner.run('Work', [], { breakOnEntry: true });
	await vi.waitFor(() => expect(signal).toBeDefined(), { timeout: 5000 });
	const wall = runner.limits.maxWallMillis + runner.limits.graceMillis;
	expect([...active.keys()]).toEqual([wall]);
	active.get(wall)!();
	expect((await result).status).toBe('stopped');
	expect(signal.aborted).toBe(true);
	expect((await runner.run('Work')).ok).toBe(true);
	expect(started.count).toBe(2);
});
