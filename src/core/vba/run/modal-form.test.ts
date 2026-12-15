import { afterEach, describe, expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import type { VbaRunModule } from './protocol';
import { VbaRunner, type VbaRunnerOptions } from './runner';
import { channel } from './test-channel';
import { bindVbaUserForm, type VbaUserFormState } from './user-form';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const main: VbaRunModule = {
	name: 'Main',
	kind: 'standard',
	source: `Option Explicit
Sub OpenForm()
Debug.Print "before"
Details.Show
Debug.Print "after " & Details.Caption
End Sub
Sub ExplicitModal()
Details.Show vbModal
Debug.Print "resumed"
End Sub`,
};
const source = `Option Explicit
Private Sub UserForm_Initialize()
Me.Caption = "Initial"
End Sub
Private Sub UserForm_Activate()
Debug.Print "activated"
End Sub
Private Sub Name_Box_Change()
Me.Caption = "Hello " & Name_Box.Text
End Sub
Private Sub Save_Click()
Debug.Print Me.Caption
Me.Hide
Debug.Print "saved"
End Sub
Private Sub UserForm_Deactivate()
Debug.Print "hidden"
End Sub`;

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const runner of runs.splice(0)) runner.dispose();
});

async function setup(formSource = source, options: Partial<VbaRunnerOptions> = {}) {
	const objects = new VbaHostObjects();
	const output: string[] = [];
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (text) => output.push(text.trim()),
		...options,
	});
	runs.push(runner);
	const views: VbaUserFormState[] = [];
	let show!: () => void;
	const shown = new Promise<void>((resolve) => {
		show = resolve;
	});
	const form = bindVbaUserForm(
		objects,
		{ name: 'Details', kind: 'form', source: formSource },
		{
			allowModal: true,
			controls: [
				{ name: 'Name_Box', kind: 'TextBox' },
				{ name: 'Save', kind: 'CommandButton' },
				{ name: 'Disabled', kind: 'CommandButton', enabled: false },
			],
			onChange: (view) => {
				views.push(view);
				if (view.visible) show();
			},
		},
	);
	const loaded = await runner.load({
		modules: [main, form.module],
		documentObjects: [form.documentObject],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(loaded.modal).toBe(true);
	expect((await form.initialize(runner, loaded)).ok).toBe(true);
	const open = async (procedure = 'Main.OpenForm') => {
		const result = runner.run(procedure);
		await Promise.race([
			shown,
			result.then((failure) => {
				throw new Error('Show returned prematurely: ' + JSON.stringify(failure));
			}),
		]);
		expect(views[0]).toMatchObject({ visible: true, modal: true });
		return { result };
	};
	return { form, views, runner, output, open };
}

describe('modal UserForm in the macro Worker', () => {
	it('resumes the waiting caller when the host dismisses the form', async () => {
		const { form, output, open, views } = await setup();
		const run = await open();
		expect(await form.hide()).toMatchObject({ ok: true });
		expect(await run.result).toMatchObject({ ok: true });
		expect(views.at(-1)?.visible).toBe(false);
		expect(output).toEqual(['before', 'activated', 'hidden', 'after Initial']);
		await expect(form.hide()).rejects.toMatchObject({ number: 91 });
	});
	it('suspends the caller through Change, Click and Hide', async () => {
		const { form, runner, output, open, views } = await setup();
		const run = await open();
		expect(runner.busy).toBe(true);
		expect(output).toEqual(['before', 'activated']);
		await expect(form.click('Disabled')).rejects.toMatchObject({ number: 5 });
		await expect(form.input('Name_Box', 'x'.repeat(32768))).rejects.toMatchObject({ number: 380 });
		const change = form.input('Name_Box', 'Chris');
		await expect(form.click('Save')).rejects.toMatchObject({ number: 5 });
		expect((await change).ok).toBe(true);
		expect(form.snapshot().caption).toBe('Hello Chris');
		expect((await form.click('Save')).ok).toBe(true);
		expect(await run.result).toMatchObject({ status: 'completed' });
		expect(output).toEqual([
			'before',
			'activated',
			'Hello Chris',
			'hidden',
			'saved',
			'after Hello Chris',
		]);
		expect(views.at(-1)).toMatchObject({ visible: false, modal: false });
		await expect(form.click('Save')).rejects.toMatchObject({ number: 91 });
	});

	it('suspends explicit vbModal even without an Activate procedure', async () => {
		const { form, output, open } = await setup('Private Sub Save_Click()\nMe.Hide\nEnd Sub');
		const run = await open('ExplicitModal');
		expect(output).toEqual([]);
		expect((await form.click('Save')).ok).toBe(true);
		expect((await run.result).ok).toBe(true);
		expect(output).toEqual(['resumed']);
	});

	it.each(['cancel', 'reload', 'dispose', 'reset'] as const)(
		'dismisses on %s without resuming VBA',
		async (action) => {
			const { form, runner, open, output, views } = await setup();
			const run = await open();
			if (action === 'reload') await runner.load({ modules: [] });
			else if (action === 'cancel') runner.cancel();
			else if (action === 'reset') await runner.reset();
			else form.dispose();
			expect(await run.result).toMatchObject({ ok: false, status: 'cancel' });
			expect(views.at(-1)?.visible).toBe(false);
			expect(output).toEqual(['before', 'activated']);
			await expect(form.click('Save')).rejects.toMatchObject({
				number: action === 'cancel' || action === 'reset' ? 91 : 424,
			});
		},
	);

	it('charges handlers against the original step limit and settles the waiting click', async () => {
		const { open, form } = await setup('Private Sub Save_Click()\nDebug.Print "tick"\nEnd Sub', {
			limits: { maxSteps: 20 },
		});
		const run = await open();
		// No single click exceeds the budget. Starting a fresh run per action would never stop.
		let click = await form.click('Save');
		expect(click.ok).toBe(true);
		for (let count = 0; click.ok && count < 20; count++) click = await form.click('Save');
		expect(click).toMatchObject({ status: 'limit', ok: false });
		expect(await run.result).toMatchObject({ status: 'limit', ok: false });
		expect(form.snapshot().visible).toBe(false);
	});

	it('closes on a handler failure and reports the same error to the UI and macro caller', async () => {
		const { form, open, output } = await setup('Private Sub Save_Click()\nErr.Raise 6\nEnd Sub');
		const run = await open();
		const click = await form.click('Save');
		expect(click).toMatchObject({ status: 'runtime', error: { number: 6 } });
		expect(await run.result).toEqual(click);
		expect(form.snapshot().visible).toBe(false);
		expect(output).toEqual(['before']);
	});

	it('pauses only the compute deadline while waiting for a control', async () => {
		const timers = new Map<number, () => void>();
		const { open, form } = await setup(source, {
			limits: { maxMillis: 10000, maxWallMillis: 20000, graceMillis: 100 },
			timers: {
				now: () => 0,
				setTimeout: (fn, ms) => {
					timers.set(ms, fn);
					return ms;
				},
				clearTimeout: (id) => {
					timers.delete(Number(id));
				},
			},
		});
		const run = await open();
		expect([...timers.keys()]).toEqual([20100]);
		timers.get(20100)!();
		expect(await run.result).toMatchObject({ status: 'stopped', ok: false });
		expect(form.snapshot().visible).toBe(false);
	});

	it('checks form requests and continuation notifications on the wire', () => {
		expect(() => parseWorkerMessage({ type: 'ui', call: 1, kind: 'form', module: 'X.Y' })).toThrow(
			VbaProtocolError,
		);
		expect(() =>
			parsePageMessage({
				type: 'reply',
				call: 1,
				ok: true,
				events: [{ module: 'X', event: 'Click', args: [], modal: true }],
			}),
		).toThrow(VbaProtocolError);
	});
});
