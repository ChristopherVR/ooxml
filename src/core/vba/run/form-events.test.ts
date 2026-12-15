import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { bindVbaUserForm } from './user-form';
import { parsePageMessage } from './validate';
import { VbaProtocolError } from './wire';

async function setup(modal: boolean) {
	const objects = new VbaHostObjects();
	const output: string[] = [];
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => output.push(line.trim()),
	});
	let show!: () => void;
	const shown = new Promise<void>((resolve) => {
		show = resolve;
	});
	const form = bindVbaUserForm(
		objects,
		{
			kind: 'form',
			name: 'Panel',
			source: `Option Explicit
Private Sub UserForm_Initialize()
 Name_Box.Value = "Guest"
 Debug.Print "ready"
End Sub
Private Sub Name_Box_Change()
 Debug.Print "text " & Name_Box.Text
 Name_Box.Text = Name_Box.Text
End Sub
Private Sub Save_Change()
 Debug.Print "changed " & Save.Value
End Sub
Private Sub Save_Click()
 Debug.Print "clicked " & Save.Value
End Sub
Private Sub Reset_Click()
 Save.Value = True
 Save.Value = True
 Name_Box.Value = "New"
 Debug.Print "reset"
End Sub`,
		},
		{
			allowModal: true,
			showModal: modal,
			controls: [
				{ kind: 'CheckBox', name: 'Save' },
				{ kind: 'TextBox', name: 'Name_Box' },
				{ kind: 'CommandButton', name: 'Reset' },
			],
			onChange: (state) => {
				if (state.visible) show();
			},
		},
	);
	const loaded = await runner.load({
		modules: [
			form.module,
			{ kind: 'standard', name: 'Main', source: 'Sub ShowPanel()\nPanel.Show\nEnd Sub' },
		],
		documentObjects: [form.documentObject],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(await form.initialize(runner, loaded, { defer: true })).toMatchObject({ ok: true });
	const open = runner.run('ShowPanel');
	if (modal)
		await Promise.race([
			shown,
			open.then((r) => {
				throw Error(JSON.stringify(r));
			}),
		]);
	else expect(await open).toMatchObject({ ok: true });
	return { form, output, runner, open };
}
it.each([false, true])(
	'runs named control handlers inside the owning macro, modal %s',
	async (modal) => {
		const { form, runner, output, open } = await setup(modal);
		try {
			expect(output).toEqual(['text Guest', 'ready']);
			expect(await form.click('Reset')).toMatchObject({ ok: true });
			expect(output.splice(2)).toEqual(['changed True', 'clicked True', 'text New', 'reset']);
			expect(await form.input('Name_Box', 'New')).toMatchObject({ ok: true });
			expect(await form.click('Save')).toMatchObject({ ok: true });
			expect(output.slice(2)).toEqual(['changed False', 'clicked False']);
			expect(await form.hide()).toMatchObject({ ok: true });
			expect(await open).toMatchObject({ ok: true });
		} finally {
			runner.dispose();
		}
	},
);

it('validates the prefix, handler kind and argument shape of control events', () => {
	const event = { module: 'Panel', prefix: 'Name_Box', event: 'Change', args: [] };
	const read = (fields: object) =>
		parsePageMessage({ type: 'reply', ok: true, call: 1, events: [{ ...event, ...fields }] });
	expect(read({})).toMatchObject({ events: [event] });
	for (const fields of [
		{ prefix: 'A.B' },
		{ prefix: 'A'.repeat(41) },
		{ event: 'Initialize' },
		{ args: [{ t: 'empty' }] },
		{ event: 'Activate', modal: true },
	])
		expect(() => read(fields)).toThrow(VbaProtocolError);
});
