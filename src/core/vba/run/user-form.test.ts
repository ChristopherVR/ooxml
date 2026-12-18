import { afterEach, describe, expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import type { VbaRunModule } from './protocol';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import {
	bindVbaUserForm,
	bindVbaUserForms,
	type VbaUserFormOptions,
	type VbaUserFormState,
} from './user-form';
import { VbaProtocolError } from './wire';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const run of runs.splice(0)) run.dispose();
});

const form: VbaRunModule = {
	name: 'Greeting',
	kind: 'form',
	source: `Option Explicit
Private Sub UserForm_Initialize()
Me.Caption = "Personal details"
NameBox.Text = "Guest"
Me.Message.Caption = "Ready"
End Sub
Private Sub NameBox_Change()
Message.Caption = "Hello " & Me.NameBox.Value
End Sub
Private Sub Submit_Click()
Dim c As Object
For Each c In Me.Controls
Debug.Print c.Name
Next c
If Me.Controls(3).Value Then
Me.Controls("Message").Caption = "Saved " & Me.Controls(0).Text
End If
Me.Hide
End Sub`,
};
const main: VbaRunModule = {
	name: 'Main',
	kind: 'standard',
	source: `Option Explicit
Sub OpenForm()
Greeting.Show vbModeless
End Sub
Sub DefaultShow()
Greeting.Show
End Sub
Sub ModalShow()
Greeting.Show vbModal
End Sub
Sub NoSuch()
Debug.Print Greeting.Controls(4).Name
End Sub
Sub Oversize()
Greeting.NameBox.Value = String(32768, "a")
End Sub
Sub Disable()
Greeting.Submit.Enabled = False
End Sub`,
};
const options: VbaUserFormOptions = {
	controls: [
		{ name: 'NameBox', kind: 'TextBox' },
		{ name: 'Message', kind: 'Label' },
		{ name: 'Submit', kind: 'CommandButton', caption: 'OK' },
		{ name: 'Save', kind: 'CheckBox' },
	],
	onChange: () => {},
};

function setup() {
	const objects = new VbaHostObjects();
	const output: string[] = [];
	const runner = new VbaRunner({ objects, start: channel, debug: (t) => output.push(t) });
	runs.push(runner);
	return { objects, output, runner };
}

describe('opt-in UserForm bindings', () => {
	it('initializes, displays and invokes private handlers through the Worker', async () => {
		const { objects, runner, output } = setup();
		const views: VbaUserFormState[] = [];
		const ui = bindVbaUserForm(objects, form, {
			...options,
			onChange: (state) => views.push(state),
		});
		expect(form.kind).toBe('form');
		expect(ui.module).toEqual({ ...form, kind: 'document' });
		const loaded = await runner.load({
			modules: [main, ui.module],
			documentObjects: [ui.documentObject],
		});
		expect(loaded.diagnostics).toEqual([]);
		await expect(ui.click('Submit')).rejects.toMatchObject({ number: 91 });
		expect(await runner.run('OpenForm')).toMatchObject({
			status: 'runtime',
			error: { number: 91 },
		});
		expect(views).toHaveLength(0);
		expect(await ui.initialize(runner, loaded)).toMatchObject({ status: 'completed' });
		expect(ui.snapshot().caption).toBe('Personal details');
		expect(ui.snapshot().controls[0]?.value).toBe('Guest');
		expect(views).toHaveLength(0);
		expect(await runner.run('Main.OpenForm')).toMatchObject({ status: 'completed' });
		expect(views[0]?.visible).toBe(true);
		expect(await ui.input('namebox', 'Chris')).toMatchObject({ status: 'completed' });
		expect(ui.snapshot().controls[1]?.caption).toBe('Hello Chris');
		expect((await ui.click('Save')).ok).toBe(true);
		expect(await ui.click('Submit')).toMatchObject({ status: 'completed' });
		expect(views.at(-1)?.visible).toBe(false);
		expect(ui.snapshot().controls[1]?.caption).toBe('Saved Chris');
		expect(output.join('')).toMatch(/NameBox\s*Message\s*Submit\s*Save/);
		await expect(ui.click('Submit')).rejects.toMatchObject({ number: 91 });
		expect((await runner.run('OpenForm')).ok).toBe(true);
		expect(ui.snapshot().controls[0]?.value).toBe('Chris');
		ui.dispose();
		expect(views.at(-1)?.visible).toBe(false);
		await expect(ui.input('NameBox', 'New')).rejects.toMatchObject({ number: 424 });
	});
	it('refuses modal execution, invalid controls, disabled actions and oversized text', async () => {
		const { objects, runner } = setup();
		const ui = bindVbaUserForm(objects, form, options);
		const loaded = await runner.load({
			modules: [main, ui.module],
			documentObjects: [ui.documentObject],
		});
		expect((await ui.initialize(runner, loaded)).ok).toBe(true);
		for (const [name, number] of [
			['DefaultShow', 445],
			['ModalShow', 445],
			['NoSuch', 9],
			['Oversize', 380],
		] as const)
			expect(await runner.run(name)).toMatchObject({ status: 'runtime', error: { number } });
		expect(ui.snapshot().visible).toBe(false);
		expect((await runner.run('OpenForm')).ok).toBe(true);
		expect((await runner.run('Disable')).ok).toBe(true);
		await expect(ui.click('Submit')).rejects.toMatchObject({ number: 5 });
		await expect(ui.click('Message')).rejects.toMatchObject({ number: 438 });
		await expect(ui.input('NameBox', 'x'.repeat(32768))).rejects.toMatchObject({ number: 380 });
		expect(ui.snapshot().controls[0]?.value).toBe('Guest');
	});
	it('fires activation events only on Show and Hide transitions', async () => {
		const { objects, runner, output } = setup();
		const ui = bindVbaUserForm(
			objects,
			{
				...form,
				source: `Private Sub UserForm_Activate()
Debug.Print "activated"
End Sub
Private Sub UserForm_Deactivate()
Debug.Print "hidden"
End Sub`,
			},
			options,
		);
		const loaded = await runner.load({
			modules: [
				{ ...main, source: main.source + '\nSub CloseForm()\nGreeting.Hide\nEnd Sub' },
				ui.module,
			],
			documentObjects: [ui.documentObject],
		});
		expect(loaded.diagnostics).toEqual([]);
		expect((await ui.initialize(runner, loaded)).ok).toBe(true);
		expect(output).toEqual([]);
		for (const command of ['OpenForm', 'OpenForm', 'CloseForm', 'CloseForm', 'OpenForm'])
			expect(await runner.run(command)).toMatchObject({ status: 'completed' });
		expect(await ui.hide()).toMatchObject({ ok: true });
		ui.dispose();
		expect(objects.takeEvents()).toEqual([]);
		expect(output.map((line) => line.trim())).toEqual([
			'activated',
			'hidden',
			'activated',
			'hidden',
		]);
	});
	it('isolates controls across modeless designs', async () => {
		const { objects, runner } = setup();
		const bindings = bindVbaUserForms(objects, [
			{ ...options, module: form, showModal: false },
			{ module: { ...form, name: 'Other', source: '' }, controls: [], onChange: () => {} },
		]);
		const loaded = await runner.load({
			modules: [
				...bindings.map((b) => b.module),
				{
					...main,
					source: main.source + '\nSub Foreign()\nDebug.Print Other.NameBox.Text\nEnd Sub',
				},
			],
			documentObjects: bindings.map((b) => b.documentObject),
		});
		for (const binding of bindings)
			expect((await binding.initialize(runner, loaded)).ok).toBe(true);
		expect((await runner.run('DefaultShow')).ok).toBe(true);
		expect(bindings[0]?.snapshot().visible).toBe(true);
		expect(bindings[1]?.snapshot().visible).toBe(false);
		expect(await runner.run('Foreign')).toMatchObject({
			status: 'runtime',
			error: { number: 438 },
		});
	});
	it('expires form UI callbacks as soon as another project starts loading', async () => {
		const { objects, runner } = setup();
		const ui = bindVbaUserForm(objects, form, options);
		const loaded = await runner.load({
			modules: [main, ui.module],
			documentObjects: [ui.documentObject],
		});
		expect((await ui.initialize(runner, loaded)).ok).toBe(true);
		expect((await runner.run('OpenForm')).ok).toBe(true);
		const reload = runner.load({ modules: [main] });
		// The old worker is still loaded until the runner's serial queue advances.
		await expect(ui.click('Submit')).rejects.toMatchObject({ number: 424 });
		await reload;
		await expect(ui.click('Submit')).rejects.toMatchObject({ number: 424 });
		await expect(ui.input('NameBox', 'Other')).rejects.toMatchObject({ number: 424 });
		expect(ui.snapshot().controls[0]?.value).toBe('Guest');
	});
	it('checks initial designs before registering objects', () => {
		for (const controls of [
			[{ name: 'Show', kind: 'TextBox' }],
			[{ name: 'a.b', kind: 'TextBox' }],
			[
				{ name: 'a', kind: 'TextBox' },
				{ name: 'A', kind: 'Label' },
			],
			Array.from({ length: 129 }, (_, i) => ({ name: 'A' + i, kind: 'TextBox' as const })),
		] as const) {
			const objects = new VbaHostObjects();
			expect(() => bindVbaUserForm(objects, form, { ...options, controls })).toThrow(
				VbaProtocolError,
			);
			expect(objects.classes()).toEqual([]);
		}
		expect(() => bindVbaUserForm(new VbaHostObjects(), main, options)).toThrow(VbaProtocolError);
	});
});
