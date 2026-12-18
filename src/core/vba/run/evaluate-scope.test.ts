import { afterEach, expect, it } from 'vitest';
import type { VbaRunModule } from './protocol';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

let runner: VbaRunner;
afterEach(() => runner?.dispose());

/** Evaluates each expression where `Work` reaches `Stop`. */
async function evaluate(modules: Record<string, string>, code: readonly string[]) {
	let answers: unknown[] = [];
	let printed = '';
	runner = new VbaRunner({
		start: channel,
		debug: (text) => (printed += text),
		async onPause() {
			const results = (await runner.evaluate(code)) ?? [];
			answers = results.map(({ value, error }) => error ?? value?.value);
			return 'continue' as const;
		},
	});
	const loaded = await runner.load({
		modules: Object.entries(modules).map(([name, source]): VbaRunModule => ({
			name,
			kind: 'standard',
			source,
		})),
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(await runner.run('Main.Work', [], {})).toMatchObject({ ok: true });
	return { answers, printed };
}

const overflow = { reason: 'runtime', number: 6 };

it('reads variables with their declared types, as the macro does', async () => {
	const { answers, printed } = await evaluate(
		{
			Main: `DefInt Q
Enum Color
 Red = 1
End Enum
Sub Work()
 Dim s As String, n As Long, i As Integer, v As Variant, w, x
 Dim p%, t$, shade As Color, b As Byte, f As String * 3
 s = "5": n = 5: i = 32767: v = "5": w = i: p = i: t = "5": shade = Red: b = 255: f = "ab"
 q1 = i
 r& = 2147483647
 x = 5
 Debug.Print s = n; t = n; v = n; v = x
 Stop
End Sub`,
		},
		[
			's = n',
			't = n',
			'v = n',
			'v = x',
			'i + 1',
			'p + 1',
			'q1 + 1',
			'r + 1',
			'w + 1',
			'b + b',
			'shade + 1',
			'f = "ab "',
			'TypeName(b)',
		],
	);
	expect(answers).toMatchObject([
		true,
		true,
		true,
		false,
		overflow,
		overflow,
		overflow,
		overflow,
		32768,
		overflow,
		2,
		true,
		'Byte',
	]);
	// The macro itself says the same.
	expect(printed).toBe('TrueTrueTrueFalse');
});

it('reads parameters and a function result with their declared types', async () => {
	const { answers } = await evaluate(
		{
			Main: `Sub Work()
 Dim x As Long
 x = Twice(32767, "5")
End Sub
Function Twice(ByVal n As Integer, s$) As Integer
 Twice = n
 Stop
End Function`,
		},
		['n + 1', 's = 5', 'Twice + 1'],
	);
	expect(answers).toMatchObject([overflow, true, overflow]);
});

it('resolves module-qualified constants, and ignores those an expression does not use', async () => {
	const { answers } = await evaluate(
		{
			Main: `Private Const Outer = Other.Base
Private Const Own = 2, Pair = Main.Own + 1
Sub Work()
 Const Nested = Other.Base + Own
 Dim n As Long
 n = 1
 Stop
End Sub`,
			Other: `Public Const Base = Deep.Root * 2
Private Const Secret = 1
Public total As Long
Public Enum Level
 High = 9
End Enum`,
			Deep: 'Public Const Root = 5',
		},
		[
			'n + 1',
			'Outer',
			'Nested',
			'Pair',
			'Other.Base + Main.Own',
			'Other.Level.High + Level.High + Other.High',
			'Other.Secret',
			'Other.total',
		],
	);
	expect(answers).toEqual([
		2,
		10,
		12,
		3,
		12,
		27,
		{ reason: 'name', name: 'Other.Secret' },
		{ reason: 'name', name: 'Other.total' },
	]);
});

it('refuses a line continuation after the expression, inside a comment too', async () => {
	const { answers } = await evaluate(
		{ Main: 'Sub Work()\n Dim n As Long\n n = 1\n Stop\nEnd Sub' },
		["n ' note _", 'n _', "n ' note _  ", "n ' note_"],
	);
	expect(answers).toMatchObject([
		{ reason: 'syntax' },
		{ reason: 'syntax' },
		{ reason: 'syntax' },
		1,
	]);
});
