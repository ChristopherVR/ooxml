// A form with one control of each kind, bound to the real Worker protocol, for the form tests.
import { expect } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { VbaRunner, type VbaRunnerOptions } from './runner';
import { channel } from './test-channel';
import { bindVbaUserForm, type VbaUserFormControl, type VbaUserFormState } from './user-form';

const runs: VbaRunner[] = [];
/** Stops the Workers a test started. */
export function closeForms(): void {
	for (const runner of runs.splice(0)) runner.dispose();
}

const controls: VbaUserFormControl[] = [
	{ name: 'Pickup', kind: 'OptionButton', groupName: 'Delivery', value: true },
	{ name: 'Post', kind: 'OptionButton', groupName: 'delivery' },
	{ name: 'Cash', kind: 'OptionButton' },
	{ name: 'Express', kind: 'ToggleButton' },
	{ name: 'Cities', kind: 'ListBox' },
	{ name: 'Tags', kind: 'ListBox', multiSelect: 1 },
	{ name: 'Country', kind: 'ComboBox', style: 2 },
	{ name: 'Carrier', kind: 'ComboBox' },
	{ name: 'Count', kind: 'SpinButton', min: 0, max: 5, smallChange: 2 },
	{ name: 'Level', kind: 'ScrollBar', min: 100, max: 0, value: 40, largeChange: 10 },
	{ name: 'Note', kind: 'TextBox', maxLength: 5 },
	{ name: 'Status', kind: 'Label' },
	{ name: 'Go', kind: 'CommandButton' },
];

/** Prints every event these controls raise. */
export const trace = [
	...['Pickup', 'Post', 'Cash', 'Express', 'Cities', 'Tags', 'Country', 'Carrier'].flatMap((c) => [
		[c, 'Change'],
		[c, 'Click'],
	]),
	['Count', 'Change'],
	['Count', 'SpinUp'],
	['Count', 'SpinDown'],
	['Level', 'Change'],
	['Level', 'Scroll'],
	['Go', 'Click'],
]
	.map(([c, e]) => `Private Sub ${c}_${e}()\nDebug.Print "${c}_${e}"\nEnd Sub`)
	.join('\n');

export async function setup(
	main: string,
	source = trace,
	options: Partial<VbaRunnerOptions> = {},
	modal = false,
	constants: Readonly<Record<string, number>> = {},
) {
	const objects = new VbaHostObjects();
	const output: string[] = [];
	const views: VbaUserFormState[] = [];
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => output.push(line.trim()),
		...options,
	});
	runs.push(runner);
	let present!: () => void;
	const shown = new Promise<void>((resolve) => {
		present = resolve;
	});
	const form = bindVbaUserForm(
		objects,
		{ name: 'Panel', kind: 'form', source: `Option Explicit\n${source}` },
		{
			controls,
			showModal: modal,
			allowModal: modal,
			onChange: (state) => {
				views.push(state);
				if (state.visible) present();
			},
		},
	);
	const loaded = await runner.load({
		modules: [{ name: 'Main', kind: 'standard', source: `Option Explicit\n${main}` }, form.module],
		documentObjects: [form.documentObject],
		constants,
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(await form.initialize(runner, loaded, { defer: true })).toMatchObject({ ok: true });
	const control = (name: string) => form.snapshot().controls.find((c) => c.name === name)!;
	/** What a macro printed. */
	const run = async (name: string) => {
		output.length = 0;
		const result = await runner.run(name);
		return result.ok ? [...output] : result.error?.number;
	};
	return { runner, form, output, views, control, run, shown };
}

export const work = (body: string, name = 'Work') => `Sub ${name}()\n${body}\nEnd Sub`;
