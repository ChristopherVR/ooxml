import { VbaRunner } from '../../../vba/run/runner';
import { channel } from '../../../vba/run/test-channel';
import type { SecurityCase } from '../case';

/** Every pass leaves another set of these variables holding a scalar. */
const names = ['a', 'b', 'c', 'd', 'e', 'f'];

export const cases: readonly SecurityCase[] = [
	{
		name: 'a breakpoint condition compiles only the constants it needs, however many a project has',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const constants = Array.from({ length: 10_000 }, (_, i) => `Const c${i} = ${i}`);
			const source = [
				...constants,
				'Sub Work()',
				`Dim i As Long, ${names.join(', ')}`,
				'For i = 0 To 63',
				...names.map((name, bit) => `If i And ${2 ** bit} Then ${name} = 1 Else ${name} = Array()`),
				'Debug.Print i',
				'Next',
				'End Sub',
			];
			let pauses = 0;
			const runner = new VbaRunner({
				start: channel,
				onPause() {
					pauses++;
					return 'continue';
				},
			});
			await runner.load({
				modules: [{ name: 'Main', kind: 'standard', source: source.join('\n') }],
			});
			const line = source.indexOf('Debug.Print i') + 1;
			const { ok } = await runner.run('Main.Work', [], {
				breakpoints: [{ module: 'Main', line, condition: 'i = c5' }],
			});
			runner.dispose();
			return { ok, pauses };
		},
		expected: { ok: true, pauses: 1 },
	},
];
