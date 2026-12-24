import { afterEach, describe, expect, it } from 'vitest';
import type { VbaEvaluation } from './debug';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { closeForms, setup, work } from './test-form';

let runner: VbaRunner | undefined;
afterEach(() => {
	closeForms();
	runner?.dispose();
	runner = undefined;
});

/** `before` and `after` with spaces between them, as long as VBA lets a line be. */
const line = (before: string, after: string) =>
	before + ' '.repeat(1023 - before.length - after.length) + after;

// The Worker adds calls to a form's code and writes procedures for watches. What it adds must not
// make a line longer than VBA takes when the user's own line is not.
describe('lines as long as VBA takes', () => {
	it.each([
		line('Private Sub UserForm_Initialize(): Cities.AddItem "a":', 'End Sub'),
		`Private Sub UserForm_Initialize()\n${line('Cities.AddItem "a":', 'Exit Sub')}\nEnd Sub`,
	])('runs an Initialize handler', async (code) => {
		const { run, control } = await setup(work('Panel.Cities.AddItem "b"'), code);
		expect(await run('Work')).toEqual([]);
		expect(control('Cities').list).toEqual(['a', 'b']);
	});

	it.each([
		['declared', line('Sub UserForm_Initialize(): Cities.AddItem "a":', 'End Sub'), 'x = 1'],
		[
			'called',
			'Sub UserForm_Initialize()\nCities.AddItem "a"\nEnd Sub',
			line('x = 1:', 'UserForm_Initialize'),
		],
	])('runs a form whose handler is %s on such a line', async (_, handler, call) => {
		const { run, control } = await setup(
			work('Panel.Again'),
			`${handler}\nPublic Sub Again()\nDim x\n${call}\nIf x = 2 Then UserForm_Initialize\nEnd Sub`,
		);
		expect(await run('Work')).toEqual([]);
		expect(control('Cities').list[0]).toBe('a');
	});

	it('evaluates a watch that names many variables, or fills its line', async () => {
		const names = Array.from({ length: 32 }, (_, i) => `quantityOfOrderedItems${i}`);
		const seen: (readonly VbaEvaluation[] | undefined)[] = [];
		const current = (runner = new VbaRunner({
			start: channel,
			async onPause() {
				seen.push(
					await current.evaluate([names.join('+'), line('quantityOfOrderedItems0 +', '1')], 0),
				);
				return 'continue' as const;
			},
		}));
		const declared = names.map((name) => `Dim ${name} As Long: ${name} = 1`).join('\n');
		await current.load({
			modules: [
				{ name: 'Main', kind: 'standard', source: `Sub Work()\n${declared}\nStop\nEnd Sub` },
			],
		});
		const settings = { breakpoints: [{ module: 'Main', line: names.length + 2 }] };
		expect((await current.run('Main.Work', [], settings)).ok).toBe(true);
		expect(seen[0]).toEqual([{ value: { vt: 3, value: 32 } }, { value: { vt: 3, value: 2 } }]);
	});
});
