import { afterEach, describe, expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { VbaRunner, type VbaRunnerOptions } from './runner';
import { channel } from './test-channel';
import { bindVbaUserForm, type VbaUserFormControl, type VbaUserFormState } from './user-form';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const runner of runs.splice(0)) runner.dispose();
});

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
const trace = [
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

async function setup(
	main: string,
	source = trace,
	options: Partial<VbaRunnerOptions> = {},
	modal = false,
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

const work = (body: string, name = 'Work') => `Sub ${name}()\n${body}\nEnd Sub`;

describe('UserForm choice and range controls', () => {
	it('keeps one option of a group and raises Click only for the one that becomes True', async () => {
		const { run, control } = await setup(
			[
				work('Panel.Post.Value = True\nPanel.Post.Value = True'),
				work('Panel.Cash = True: Debug.Print Panel.Post.Value; Panel.Cash.GroupName = ""', 'Other'),
				work('Panel.Post = False', 'None'),
			].join('\n'),
		);
		expect(await run('Work')).toEqual(['Pickup_Change', 'Post_Change', 'Post_Click']);
		expect(control('Pickup').value).toBe(false);
		expect(await run('Other')).toEqual(['Cash_Change', 'Cash_Click', 'TrueTrue']);
		expect(await run('None')).toEqual(['Post_Change']);
	});

	it('fills a list from code and follows its selection through inserted and removed rows', async () => {
		const { run, control } = await setup(
			work(`With Panel.Cities
.AddItem "Oslo"
.AddItem 5
.AddItem "Bern", 0
.ListIndex = 1
Debug.Print .Value; .ListCount; .List(2); .Text; .Selected(1)
.AddItem "Accra", 0
Debug.Print .ListIndex; .Value
.List(2) = "Bergen"
.RemoveItem 0
Debug.Print .ListIndex; .Value
.RemoveItem .ListIndex
Debug.Print .ListIndex; IsNull(.Value)
.Clear
Debug.Print .ListCount
End With`),
		);
		expect(await run('Work')).toEqual([
			'Cities_Change',
			'Cities_Click',
			'Oslo 3 5OsloTrue',
			'2 Oslo',
			'Cities_Change',
			'1 Bergen',
			'Cities_Change',
			'-1 True',
			'0',
		]);
		expect(control('Cities')).toMatchObject({ list: [], listIndex: -1, value: null });
	});

	it('assigns and reads a whole list as an array', async () => {
		const { run, control } = await setup(
			work(`Dim rows As Variant
Panel.Cities.List = Array("One", 2, True)
rows = Panel.Cities.List
Debug.Print UBound(rows, 1); UBound(rows, 2); rows(1, 0)
Debug.Print IsNull(Panel.Tags.List)
Panel.Country.List = rows
Panel.Country.Value = "One"
Debug.Print Panel.Country.ListIndex; Panel.Country.MatchFound`),
		);
		expect(await run('Work')).toEqual([
			'2  0 2',
			'True',
			'Country_Change',
			'Country_Click',
			'0 True',
		]);
		expect(control('Country').list).toEqual(['One', '2', 'True']);
	});

	it('selects several rows and reports them through Selected', async () => {
		const { run, form, control } = await setup(
			[
				work(`Panel.Tags.List = Array("a", "b", "c")
Panel.Tags.Selected(2) = True
Panel.Tags.Selected(0) = True
Panel.Tags.Selected(9) = True
Debug.Print Panel.Tags.Selected(1); IsNull(Panel.Tags.Value); Panel.Tags.MultiSelect = fmMultiSelectMulti
Panel.Show`),
				work('Panel.Tags.Value = "a"', 'Bad'),
			].join('\n'),
		);
		expect(await run('Work')).toEqual(['Tags_Change', 'Tags_Change', 'FalseTrueTrue']);
		expect(control('Tags').selected).toEqual([0, 2]);
		expect(await form.act('Tags', { kind: 'select', rows: [0, 1] })).toMatchObject({ ok: true });
		expect(control('Tags')).toMatchObject({ selected: [0, 1], listIndex: 1 });
		for (const rows of [[1, 0], [0, 0], [3], [-1], [0.5], [Number.NaN]])
			await expect(form.act('Tags', { kind: 'select', rows })).rejects.toMatchObject({
				number: 380,
			});
		expect(await run('Bad')).toBe(380);
	});

	it('matches typed combo text and restricts a drop-down list to its rows', async () => {
		const { run, form, control, output } = await setup(
			[
				work(`Panel.Country.AddItem "Norway"
Panel.Carrier.List = Array("Air", "Sea", "Sea")
Panel.Show`),
				work('Panel.Country.Value = "Peru"', 'Bad'),
				work('Panel.Carrier.Value = Null', 'Nothing_'),
			].join('\n'),
		);
		await run('Work');
		expect(await run('Bad')).toBe(380);
		expect(await run('Nothing_')).toBe(94);
		output.length = 0;
		await form.input('Carrier', 'Ai');
		expect(control('Carrier')).toMatchObject({ value: 'Ai', listIndex: -1 });
		await form.input('Carrier', 'Air');
		await form.input('Carrier', 'Sea');
		await form.act('Carrier', { kind: 'select', rows: [2] });
		expect(output).toEqual([
			'Carrier_Change',
			'Carrier_Change',
			'Carrier_Click',
			// Two rows say Sea, so typing it does not choose one.
			'Carrier_Change',
			'Carrier_Click',
		]);
		expect(control('Carrier')).toMatchObject({ value: 'Sea', listIndex: 2 });
		await expect(form.input('Country', 'Norway')).rejects.toMatchObject({ number: 438 });
		await expect(form.input('Note', 'longer')).rejects.toMatchObject({ number: 380 });
	});

	it('steps, scrolls and bounds ranges, including one that runs backwards', async () => {
		const { run, form, control, output } = await setup(
			[
				work('Panel.Show'),
				work('Panel.Count.Max = 3\nPanel.Status.Caption = Panel.Count.Value', 'Shrink'),
				work('Panel.Level.Value = 101', 'Bad'),
				work('Panel.Level = 7.5: Debug.Print Panel.Level', 'Rounds'),
			].join('\n'),
		);
		await run('Work');
		for (const up of [true, true, true, true, false]) await form.act('Count', { kind: 'spin', up });
		expect(output).toEqual([
			...['Count_Change', 'Count_SpinUp', 'Count_Change', 'Count_SpinUp'],
			...['Count_Change', 'Count_SpinUp', 'Count_Change', 'Count_SpinDown'],
		]);
		await form.act('Count', { kind: 'spin', up: true });
		expect(await run('Shrink')).toEqual(['Count_Change']);
		expect(control('Status').caption).toBe('3');
		output.length = 0;
		await form.act('Level', { kind: 'scroll', value: 41, done: false });
		await form.act('Level', { kind: 'scroll', value: 60, done: false });
		await form.act('Level', { kind: 'scroll', value: 60, done: true });
		await form.act('Level', { kind: 'scroll', value: 60, done: true });
		expect(output).toEqual(['Level_Scroll', 'Level_Scroll', 'Level_Change']);
		expect(await run('Bad')).toBe(380);
		await expect(
			form.act('Level', { kind: 'scroll', value: -1, done: true }),
		).rejects.toMatchObject({ number: 380 });
		expect(await run('Rounds')).toEqual(['Level_Change', '8']);
	});

	it('runs a button from code, holds Null in a toggle and moves the focus', async () => {
		const { run, form } = await setup(
			[
				work(`Panel.Go.Value = True
Panel.Express.Value = Null
Panel.Express.Value = True
Panel.Cities.SetFocus
Panel.Cities.Tag = 12
Debug.Print Panel.Cities.Tag; Panel.Go.Value
Panel.Show`),
				work('Panel.Cities.Visible = False: Panel.Cities.SetFocus', 'Bad'),
			].join('\n'),
		);
		expect(await run('Work')).toEqual([
			'Go_Click',
			'Express_Change',
			'Express_Change',
			'Express_Click',
			'12False',
		]);
		expect(form.snapshot().focus).toEqual({ name: 'Cities', request: 1 });
		expect(await run('Bad')).toBe(2110);
	});

	it('delivers spin and scroll handlers to a modal form', async () => {
		const { runner, form, output, shown } = await setup(work('Panel.Show'), trace, {}, true);
		const run = runner.run('Work');
		await shown;
		await form.act('Count', { kind: 'spin', up: true });
		await form.act('Level', { kind: 'scroll', value: 1, done: false });
		await form.act('Post', { kind: 'press' });
		expect(output).toEqual([
			...['Count_Change', 'Count_SpinUp', 'Level_Scroll'],
			...['Pickup_Change', 'Post_Change', 'Post_Click'],
		]);
		await form.hide();
		expect(await run).toMatchObject({ ok: true });
	});

	it('stops handlers that change each other for ever', async () => {
		const loop = `Private Sub Note_Change()
Carrier.Text = Carrier.Text & "x"
End Sub
Private Sub Carrier_Change()
Note.Text = Note.Text & "x"
End Sub
Private Sub Go_Click()
Go.Value = True
End Sub`;
		const { run, form } = await setup(work('Panel.Show'), loop);
		await run('Work');
		for (const act of [() => form.input('Note', 'a'), () => form.click('Go')]) {
			const result = await act();
			expect(result.ok).toBe(false);
			expect(['limit', 'runtime']).toContain(result.status);
		}
		// The next action starts clean.
		expect(await form.act('Count', { kind: 'spin', up: true })).toMatchObject({ ok: true });
	});

	it('bounds what the lists of a form hold together', async () => {
		const { run, control } = await setup(
			[
				work(`Dim rows(0 To 9998) As Variant
Panel.Cities.List = rows
Panel.Tags.AddItem "last"
On Error Resume Next
Panel.Tags.AddItem "over"
Debug.Print Err.Number; Panel.Tags.ListCount
Panel.Cities.Clear
Err.Clear
Panel.Tags.AddItem "fits"
Debug.Print Err.Number
Err.Clear
Dim i As Long
For i = 1 To 40: Panel.Cities.AddItem String(32767, "a"): Next
Debug.Print Err.Number; Panel.Cities.ListCount`),
				work('Panel.Cities.AddItem "a", 1', 'Beyond'),
				work('Debug.Print Panel.Tags.List(5)', 'Missing'),
				work('Panel.Tags.RemoveItem 5', 'Remove'),
				work('Panel.Tags.List = Array(Array(1))', 'Nested'),
			].join('\n'),
		);
		expect(await run('Work')).toEqual(['7  1', '0', '7  32']);
		expect(control('Cities').list).toHaveLength(32);
		await run('Clear');
		expect(await run('Beyond')).toEqual([]);
		expect(await run('Missing')).toBe(381);
		expect(await run('Remove')).toBe(5);
		expect(await run('Nested')).toBe(13);
	});

	it('checks the design values of each kind', () => {
		for (const control of [
			{ kind: 'SpinButton', value: 1.5 },
			{ kind: 'SpinButton', max: 3, value: 4 },
			{ kind: 'ScrollBar', max: 2 ** 40 },
			{ kind: 'OptionButton', value: 'yes' },
			{ kind: 'ListBox', value: 'x' },
			{ kind: 'Label', list: ['x'] },
			{ kind: 'constructor' },
		])
			expect(() =>
				bindVbaUserForm(
					new VbaHostObjects(),
					{ name: 'Panel', kind: 'form', source: '' },
					{ controls: [{ name: 'A', ...control } as VbaUserFormControl], onChange: () => {} },
				),
			).toThrow(VbaProtocolError);
	});
});

describe('UserForm state between runs', () => {
	const initialize = `Private Sub UserForm_Initialize()
Cities.AddItem "Oslo"
If Cities.ListCount > 1 Then Debug.Print "leaked"
Debug.Print "init"
End Sub`;

	it('starts from the design after End, also with a modeless form open', async () => {
		const { run, control, views } = await setup(
			[work('Panel.Note.Text = "kept"\nPanel.Show'), work('End', 'Finish')].join('\n'),
			initialize,
		);
		expect(await run('Work')).toEqual(['init']);
		expect(await run('Finish')).toEqual([]);
		expect(views.at(-1)).toMatchObject({ visible: false });
		expect(control('Cities').list).toEqual([]);
		expect(control('Note').value).toBe('');
		expect(await run('Work')).toEqual(['init']);
		expect(control('Cities').list).toEqual(['Oslo']);
	});

	it('closes and clears an open form on Reset', async () => {
		const { runner, run, control, views } = await setup(work('Panel.Show'), initialize);
		await run('Work');
		await runner.reset();
		expect(views.at(-1)).toMatchObject({ visible: false });
		expect(control('Cities').list).toEqual([]);
		expect(await run('Work')).toEqual(['init']);
	});

	it('clears what a failed Initialize left behind', async () => {
		const { run, control } = await setup(
			work('Panel.Show'),
			`${initialize.replace('Debug.Print "init"', 'Fail')}
Private Sub Fail()
Err.Raise 6
End Sub`,
		);
		expect(await run('Work')).toBe(6);
		expect(control('Cities').list).toEqual([]);
		expect(await run('Work')).toBe(6);
	});

	it('closes a modeless form whose Worker was stopped', async () => {
		let receive!: (data: unknown) => void;
		const { runner, run, control, views } = await setup(work('Panel.Show'), initialize, {
			start: () => {
				const inner = channel();
				return {
					...inner,
					onMessage(listener) {
						receive = listener;
						return inner.onMessage(listener);
					},
				};
			},
		});
		await run('Work');
		receive({ type: 'nonsense' });
		expect(views.at(-1)).toMatchObject({ visible: false });
		expect(control('Cities').list).toEqual([]);
		runner.dispose();
	});

	it('does not initialize a loaded form again from the Immediate window', async () => {
		const { runner, run, control, output } = await setup(work('Panel.Show'), initialize);
		await run('Work');
		output.length = 0;
		expect(
			await runner.immediate('Panel.Note.Text = "a": Debug.Print Panel.Cities.ListCount'),
		).toMatchObject({ ok: true });
		expect(output).toEqual(['1']);
		expect(control('Note').value).toBe('a');
	});

	it('leaves nothing of an Immediate copy in a form the program has not loaded', async () => {
		const { runner, run, control, output } = await setup(work('Panel.Show'), initialize);
		expect(await runner.immediate('Panel.Note.Text = "a"')).toMatchObject({ ok: true });
		expect(output).toEqual(['init']);
		expect(control('Note').value).toBe('');
		expect(await run('Work')).toEqual(['init']);
	});
});

it('checks conversions and released forms on the wire', () => {
	const result = { type: 'result', id: 1, result: { status: 'end', ok: true } };
	expect(parseWorkerMessage({ ...result, released: ['Panel'] })).toMatchObject({
		released: ['Panel'],
	});
	for (const released of ['Panel', ['A.B'], Array.from({ length: 33 }, () => 'A')])
		expect(() => parseWorkerMessage({ ...result, released })).toThrow(VbaProtocolError);
	expect(() =>
		parsePageMessage({
			type: 'load',
			id: 1,
			modules: [],
			classes: [{ name: 'X', members: [{ name: 'Y', let: true, as: 'object' }] }],
		}),
	).toThrow(VbaProtocolError);
});
