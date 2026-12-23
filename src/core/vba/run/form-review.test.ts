import { afterEach, describe, expect, it } from 'vitest';
import { closeForms, setup, work } from './test-form';

afterEach(closeForms);

const clean = (extra = '') => `Private Sub UserForm_Initialize()
${extra}Cities.AddItem "a"
Cities.AddItem "b"
If Tag_ < 2 Then
Tag_ = Tag_ + 1
Err.Raise 6
End If
End Sub`;

describe('a UserForm whose Initialize fails under On Error Resume Next', () => {
	it.each(['Private Tag_ As Long\n', 'Private Tag_ As Long\nPrivate Kept As Object\n'])(
		'starts each attempt from the design (%#)',
		async (declarations) => {
			const held = declarations.includes('Kept');
			const { run, control } = await setup(
				work(`Dim i As Long
On Error Resume Next
For i = 1 To 3
Err.Clear
Panel.Note.Text = "try"
Debug.Print Err.Number
Next
Debug.Print Panel.Cities.ListCount`),
				declarations +
					clean(held ? 'If Kept Is Nothing Then Set Kept = Cities\nKept.AddItem "k"\n' : ''),
			);
			expect(await run('Work')).toEqual(['6', '6', '0', held ? '3' : '2']);
			expect(control('Cities').list).toEqual(held ? ['k', 'a', 'b'] : ['a', 'b']);
		},
	);

	it('resets the form when the trapped failure was the last use of it', async () => {
		const { run, control } = await setup(
			work('On Error Resume Next\nPanel.Note.Text = "try"'),
			`Private Tag_ As Long\n${clean()}`,
		);
		expect(await run('Work')).toEqual([]);
		expect(control('Cities').list).toEqual([]);
	});

	it.each([
		'UserForm_Initialize( _\n)',
		"UserForm_Initialize _\n( _\n) ' fills",
		'[UserForm_Initialize]  (  )',
	])('resets the form whatever the shape of the header: %j', async (header) => {
		const { run, control } = await setup(
			work('Panel.Note.Text = "try"'),
			`Private Sub ${header}\nCities.AddItem "a"\nErr.Raise 6\nEnd Sub`,
		);
		expect(await run('Work')).toBe(6);
		expect(control('Cities').list).toEqual([]);
	});

	it('follows the conditional compilation constants of the project', async () => {
		const { run, control } = await setup(
			work('Panel.Note.Text = "x"'),
			`Private Sub UserForm_Initialize()
Cities.AddItem "a"
#If A Then
Exit Sub
#End If
End Sub`,
			{},
			false,
			{ A: 1 },
		);
		expect(await run('Work')).toEqual([]);
		expect(control('Cities').list).toEqual(['a']);
	});

	it('keeps the form when code calls a finished Initialize', async () => {
		const { run, control } = await setup(
			work('Panel.Again'),
			`Public Sub Again()
Debug.Print TypeName(Me)
Note.Text = "kept"
UserForm_Initialize
End Sub
Private Sub UserForm_Initialize() ' fills the list
Cities.AddItem "a"
If Cities.ListCount > 1 Then Exit Sub
Debug.Print "first"
End Sub`,
		);
		expect(await run('Work')).toEqual(['first', 'UserForm']);
		expect(control('Note').value).toBe('kept');
		expect(control('Cities').list).toEqual(['a', 'a']);
	});

	it('does not show the added calls while stepping', async () => {
		const lines: string[] = [];
		const { runner } = await setup(
			work('Panel.Note.Text = "x"'),
			`Private Sub UserForm_Initialize()
If Note.Text = "" Then Exit Sub
Note.Text = "y"
End Sub`,
			{
				onPause: (pause) => {
					const [frame] = pause.stack;
					lines.push(`${frame!.procedure}:${frame!.line}:${frame!.column}`);
					return 'stepInto';
				},
			},
		);
		await runner.run('Work', [], { breakOnEntry: true });
		expect(lines).toEqual(['Work:3:1', 'UserForm_Initialize:3:1', 'UserForm_Initialize:3:24']);
	});
});

describe('UserForm ranges and drags', () => {
	it('raises SpinUp and SpinDown at the limit, without Change', async () => {
		const { run, form, output } = await setup(work('Panel.Show'));
		await run('Work');
		await form.act('Count', { kind: 'spin', up: false });
		for (let i = 0; i < 4; i++) await form.act('Count', { kind: 'spin', up: true });
		expect(output).toEqual([
			'Count_SpinDown',
			...['Count_Change', 'Count_SpinUp', 'Count_Change', 'Count_SpinUp'],
			...['Count_Change', 'Count_SpinUp', 'Count_SpinUp'],
		]);
	});

	it.each([
		['Panel.Level.Value = 10', 50, ['Level_Change', 'Level_Change']],
		['Panel.Level.Enabled = False\nPanel.Level.Enabled = True', 60, []],
		['Panel.Enabled = False\nPanel.Enabled = True', 60, []],
		['Panel.Level.Tag = "x"', 60, ['Level_Change']],
	])('settles an unfinished drag after %s', async (code, done, events) => {
		const { run, form, output } = await setup(
			[work('Panel.Show'), work(code, 'Assign')].join('\n'),
		);
		await run('Work');
		await form.act('Level', { kind: 'scroll', value: 60, done: false });
		await run('Assign');
		const assigned = [...output];
		output.length = 0;
		await form.act('Level', { kind: 'scroll', value: done, done: true });
		expect([...assigned, ...output]).toEqual(events);
	});
});

describe('UserForm text and list settings', () => {
	it('lets a user shorten or correct text that code made longer than MaxLength', async () => {
		const { run, form, control } = await setup(
			work('Panel.Note.Text = "too long a text"\nPanel.Show'),
		);
		await run('Work');
		await form.input('Note', 'too long a word');
		await form.input('Note', 'too long');
		await expect(form.input('Note', 'too long!')).rejects.toMatchObject({ number: 380 });
		expect(control('Note').value).toBe('too long');
	});

	it('changes the settings macros give a control before filling it', async () => {
		const { run, form, control, output } = await setup(
			[
				work(`With Panel
.Cities.MultiSelect = fmMultiSelectMulti
.Cities.List = Array("a", "b")
.Cities.Selected(0) = True
.Cities.Selected(1) = True
.Carrier.Style = fmStyleDropDownList
.Carrier.AddItem "Air"
.Carrier.MatchRequired = True
.Cash.GroupName = "DELIVERY"
.Note.MaxLength = 2
.Count.Orientation = 1
.Show
End With`),
				work('Panel.Cities.MultiSelect = 3', 'Bad1'),
				work('Panel.Carrier.Style = 1', 'Bad2'),
				work('Panel.Cities.MatchEntry = 3', 'Bad5'),
				work(
					'Debug.Print Panel.Cities.MatchEntry\nPanel.Cities.MatchEntry = fmMatchEntryNone\nDebug.Print Panel.Cities.MatchEntry',
					'Match',
				),
				work('Panel.Count.Orientation = 2', 'Bad3'),
				work('Panel.Note.MaxLength = -1', 'Bad4'),
				work('Panel.Cities.MultiSelect = 0\nDebug.Print Panel.Cities.ListIndex', 'Alone'),
			].join('\n'),
		);
		await run('Work');
		expect(control('Cities')).toMatchObject({ multiSelect: 1, selected: [0, 1] });
		expect(control('Carrier')).toMatchObject({ style: 2, matchRequired: true });
		expect(control('Count').orientation).toBe(1);
		for (const bad of ['Bad1', 'Bad2', 'Bad3', 'Bad4', 'Bad5']) expect(await run(bad)).toBe(380);
		await expect(form.input('Note', 'abc')).rejects.toMatchObject({ number: 380 });
		output.length = 0;
		await form.act('Cash', { kind: 'press' });
		expect(output).toEqual(['Pickup_Change', 'Cash_Change', 'Cash_Click']);
		expect(await run('Match')).toEqual(['0', '2']);
		expect(control('Cities').matchEntry).toBe(2);
		expect(await run('Alone')).toEqual(['-1']);
		expect(control('Cities')).toMatchObject({ multiSelect: 0, selected: [], value: null });
	});

	it('moves ListIndex with the active row of a multi-select list', async () => {
		const { run, form, control, output, views } = await setup(
			work('Panel.Tags.List = Array("a", "b", "c")\nPanel.Show'),
		);
		await run('Work');
		await form.act('Tags', { kind: 'select', rows: [], active: 2 });
		expect(control('Tags')).toMatchObject({ listIndex: 2, selected: [] });
		// The page learns of a move that raises no event.
		expect(views.at(-1)!.controls.find((c) => c.name === 'Tags')!.listIndex).toBe(2);
		await form.act('Tags', { kind: 'select', rows: [1], active: 1 });
		expect(output).toEqual(['Tags_Change']);
		for (const active of [3, -1, 0.5])
			await expect(form.act('Tags', { kind: 'select', rows: [], active })).rejects.toMatchObject({
				number: 380,
			});
	});
});

describe('UserForm multi-line text boxes', () => {
	const several = (body: string) =>
		work(`With Panel.Note
.MultiLine = True
.MaxLength = 0
${body}
End With`);

	it('exchanges line breaks with a macro as vbCrLf', async () => {
		const { run, form, control } = await setup(
			[
				several('.Text = "a" & vbCrLf & "b"\nPanel.Show'),
				work('Dim t\nFor Each t In Split(Panel.Note.Text, vbCrLf)\nDebug.Print t\nNext', 'Lines'),
			].join('\n'),
		);
		await run('Work');
		expect(control('Note').value).toBe('a\r\nb');
		await form.input('Note', 'one\ntwo\r\nthree\rfour');
		expect(control('Note').value).toBe('one\r\ntwo\r\nthree\r\nfour');
		expect(await run('Lines')).toEqual(['one', 'two', 'three', 'four']);
	});

	it('counts a line break as two characters of MaxLength', async () => {
		const { run, form, control } = await setup(several('.MaxLength = 4\nPanel.Show'));
		await run('Work');
		await form.input('Note', 'ab\n');
		await expect(form.input('Note', 'ab\nc')).rejects.toMatchObject({ number: 380 });
		expect(control('Note').value).toBe('ab\r\n');
	});

	it('lets a user edit text whose line feeds make it longer than MaxLength', async () => {
		const { run, form, control } = await setup(
			several('.MaxLength = 5\n.Text = "a" & vbLf & "b" & vbLf & "c"\nPanel.Show'),
		);
		await run('Work');
		await form.input('Note', 'a\nb\nd');
		expect(control('Note').value).toBe('a\r\nb\r\nd');
	});

	it('reads and sets the properties of the box', async () => {
		const print = 'Debug.Print .MultiLine; .WordWrap; .EnterKeyBehavior; .TabKeyBehavior';
		const { run, control } = await setup(
			work(`With Panel.Note
${print}
.MultiLine = True
.WordWrap = False
.EnterKeyBehavior = True
.TabKeyBehavior = True
${print}
End With`),
		);
		expect(await run('Work')).toEqual(['FalseTrueFalseFalse', 'TrueFalseTrueTrue']);
		expect(control('Note')).toMatchObject({
			...{ multiLine: true, wordWrap: false, enterKeyBehavior: true, tabKeyBehavior: true },
		});
	});
});
