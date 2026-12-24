import { VbaHostObjects } from '../../../vba/run/host-objects';
import { VbaRunner } from '../../../vba/run/runner';
import { channel } from '../../../vba/run/test-channel';
import { bindVbaUserForm } from '../../../vba/run/user-form';
import type { SecurityCase } from '../case';

const source = `Private Sub Grow_Click()
On Error Resume Next
Dim big As String, i As Long
big = String(32767, "a")
For i = 1 To 100
Rows.AddItem big
Next
End Sub
Private Sub Rows_Change()
Rows.ListIndex = (Rows.ListIndex + 1) Mod 2
End Sub`;

const main = `Sub Work()
Panel.Rows.AddItem "a"
Panel.Rows.AddItem "b"
Panel.Show vbModeless
End Sub
Sub Loop_()
Panel.Rows.ListIndex = 0
End Sub`;

/** What a macro reads from a form whose module is `form`, or why the project does not compile. */
async function readRows(form: string) {
	const objects = new VbaHostObjects();
	const runner = new VbaRunner({ start: channel, objects });
	const binding = bindVbaUserForm(
		objects,
		{ name: 'Panel', kind: 'form', source: form },
		{ controls: [{ name: 'Rows', kind: 'ListBox' }], onChange: () => {} },
	);
	const loaded = await runner.load({
		modules: [
			{ name: 'Main', kind: 'standard', source: 'Sub Work()\nPanel.Rows.AddItem "b"\nEnd Sub' },
			binding.module,
		],
		documentObjects: [binding.documentObject],
	});
	await binding.initialize(runner, loaded, { defer: true });
	await runner.run('Main.Work');
	const rows = binding.snapshot().controls[0]!.list;
	runner.dispose();
	return loaded.diagnostics.length ? loaded.diagnostics.map((d) => d.message) : rows;
}

const initialize = (header: string) =>
	`Private Sub UserForm_Initialize${header}\nRows.AddItem "a"\nEnd Sub`;

export const cases: readonly SecurityCase[] = [
	{
		name: 'a long run of spaces in the header of UserForm_Initialize is read once',
		limits: { ms: 3_000, heapMb: 256 },
		run: () => readRows(initialize(' '.repeat(80_000) + '( _\n)')),
		expected: ['Line too long'],
	},
	{
		name: 'a form module cannot slow down the choice of a name it does not use',
		limits: { ms: 3_000, heapMb: 256 },
		run: () => readRows(`' FormInitialize_${'1'.repeat(120_000)}\n${initialize('()')}`),
		expected: ['Line too long'],
	},
	{
		name: 'a form keeps bounded list text and ends a Change handler that changes its own list',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const objects = new VbaHostObjects();
			const runner = new VbaRunner({ start: channel, objects });
			const form = bindVbaUserForm(
				objects,
				{ name: 'Panel', kind: 'form', source },
				{
					controls: [
						{ name: 'Rows', kind: 'ListBox' },
						{ name: 'Grow', kind: 'CommandButton' },
					],
					onChange: () => {},
				},
			);
			const loaded = await runner.load({
				modules: [{ name: 'Main', kind: 'standard', source: main }, form.module],
				documentObjects: [form.documentObject],
			});
			await form.initialize(runner, loaded, { defer: true });
			await runner.run('Main.Work');
			await form.click('Grow');
			const rows = form.snapshot().controls[0]!.list.length;
			const { ok } = await runner.run('Main.Loop_');
			runner.dispose();
			return { rows, ok };
		},
		expected: { rows: 34, ok: false },
	},
];
