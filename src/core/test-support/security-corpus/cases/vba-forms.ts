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

export const cases: readonly SecurityCase[] = [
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
