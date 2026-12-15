import { afterEach, describe, expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import type { VbaRunModule, VbaWorkerMessage } from './protocol';
import { VbaRunner, type VbaWorkerChannel } from './runner';
import { channel } from './test-channel';
import { bindVbaUserForm, type VbaUserFormState } from './user-form';
import { parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const main: VbaRunModule = {
	name: 'Main',
	kind: 'standard',
	source: `Option Explicit
Sub Prepare()
	Load Details
End Sub
Sub OpenDialog()
	Details.Show
	Debug.Print "returned"
End Sub
Sub CloseDialog()
	Unload Details
End Sub
Sub Change()
	Details.Caption = "Changed"
	Details.NameBox.Enabled = False
	Details.Save.Caption = "Again"
End Sub`,
};

const source = `Option Explicit
Private attempts As Long
Private Sub UserForm_Initialize()
	Debug.Print "init"
	Me.Caption = "Initialized"
End Sub
Private Sub UserForm_Activate()
	Debug.Print "active"
End Sub
Private Sub Save_Click()
	Unload Me
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
	Debug.Print CloseMode = vbFormCode
	attempts = attempts + 1
	If attempts = 1 Then Cancel = 1
End Sub
Private Sub UserForm_Deactivate()
	Debug.Print "inactive"
End Sub`;

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const runner of runs.splice(0)) runner.dispose();
});

function receive(edit: (m: VbaWorkerMessage) => unknown): () => VbaWorkerChannel {
	return () => {
		const inner = channel();
		return {
			...inner,
			onMessage(listener) {
				return inner.onMessage((data) => listener(edit(parseWorkerMessage(data))));
			},
		};
	};
}

async function setup(
	modal = false,
	start: () => VbaWorkerChannel = channel,
	formSource = source,
	onChange?: (state: VbaUserFormState) => void,
) {
	const objects = new VbaHostObjects();
	const output: string[] = [];
	const views: VbaUserFormState[] = [];
	const runner = new VbaRunner({ start, objects, debug: (text) => output.push(text.trim()) });
	runs.push(runner);
	let present!: () => void;
	const visible = new Promise<void>((resolve) => {
		present = resolve;
	});
	const form = bindVbaUserForm(
		objects,
		{ name: 'Details', kind: 'form', source: formSource },
		{
			caption: 'Original',
			showModal: modal,
			allowModal: modal,
			controls: [
				{ name: 'NameBox', kind: 'TextBox', value: 'Sample' },
				{ name: 'Save', kind: 'CommandButton', caption: 'Save it' },
			],
			onChange: (view) => {
				onChange?.(view);
				views.push(view);
				if (view.visible) present();
			},
		},
	);
	const loaded = await runner.load({
		modules: [main, form.module],
		documentObjects: [form.documentObject],
	});
	expect(loaded.diagnostics).toEqual([]);
	expect(output).toEqual([]);
	const initial = form.snapshot();
	expect(await form.initialize(runner, loaded, { defer: true })).toMatchObject({ ok: true });
	return { runner, loaded, output, views, form, visible, initial, objects };
}

describe('Worker UserForm lifecycle', () => {
	it('loads once without showing and restores the design on successful Unload only', async () => {
		const { runner, loaded, output, views, form, initial, objects } = await setup();
		expect(loaded.lazyUserForms).toBe(true);
		expect(output).toEqual([]);
		for (const op of ['Prepare', 'Prepare'])
			expect(await runner.run(op)).toMatchObject({ ok: true });
		expect(output).toEqual(['init']);
		expect(views).toEqual([]);
		expect(form.snapshot().caption).toBe('Initialized');
		await runner.run('OpenDialog');
		await form.input('NameBox', 'Edited');
		await runner.run('Change');
		const changed = form.snapshot();
		expect(changed.controls[0]).toMatchObject({ enabled: false, value: 'Edited' });
		expect(await runner.run('CloseDialog')).toMatchObject({ ok: true });
		expect(form.snapshot()).toEqual(changed);
		expect(await runner.run('CloseDialog')).toMatchObject({ ok: true });
		expect(form.snapshot()).toEqual(initial);
		expect(views.at(-1)).toEqual(initial);
		expect(objects.takeEvents()).toEqual([]);
		expect(output).toEqual(['init', 'active', 'returned', 'True', 'True', 'inactive']);
		expect(await runner.run('OpenDialog')).toMatchObject({ ok: true });
		expect(output.slice(-3)).toEqual(['init', 'active', 'returned']);
		await runner.run('CloseDialog');
		expect(form.snapshot().visible).toBe(true);
	});

	it('handles cancelled and accepted Unload Me inside a modal action before resuming Show', async () => {
		const { runner, visible, form, output, initial } = await setup(true);
		const result = runner.run('OpenDialog');
		await Promise.race([
			visible,
			result.then(() => {
				throw new Error('Show returned prematurely');
			}),
		]);
		await form.input('NameBox', 'Held');
		expect(await form.click('Save')).toMatchObject({ ok: true });
		expect(output).toEqual(['init', 'active', 'True']);
		expect(form.snapshot().modal).toBe(true);
		expect(form.snapshot().controls[0]?.value).toBe('Held');
		expect(await form.click('Save')).toMatchObject({ ok: true });
		expect(await result).toMatchObject({ ok: true });
		expect(output).toEqual(['init', 'active', 'True', 'True', 'inactive', 'returned']);
		expect(form.snapshot()).toEqual(initial);
		expect((await runner.run('Prepare')).ok).toBe(true);
		expect(output.at(-1)).toBe('init');
	});

	it('releases a hidden form without sending Deactivate again', async () => {
		const { runner, form, output } = await setup(
			false,
			channel,
			source.replace('If attempts = 1 Then Cancel = 1', ''),
		);
		await runner.run('OpenDialog');
		await form.hide();
		await runner.run('CloseDialog');
		await runner.run('Prepare');
		expect(output).toEqual(['init', 'active', 'returned', 'inactive', 'True', 'init']);
	});

	it('supports dismissal without an event procedure', async () => {
		const { runner, form, output, visible } = await setup(true, channel, '');
		const result = runner.run('OpenDialog');
		await visible;
		expect(await form.hide()).toMatchObject({ ok: true });
		expect(await result).toMatchObject({ ok: true });
		expect(output).toEqual(['returned']);
	});

	it('falls back to explicit initialization for workers without the capability', async () => {
		const start = receive((m) => {
			if (m.type !== 'loaded') return m;
			const { lazyUserForms: _ignored, ...prior } = m;
			return prior;
		});
		const { output, loaded } = await setup(false, start);
		expect(loaded.lazyUserForms).toBeUndefined();
		expect(output).toEqual(['init']);
	});

	it.each([{ module: 'Other' }, { object: 'unregistered' }])(
		'rejects mismatched unload requests %o',
		async (bad) => {
			const start = receive((m) =>
				m.type === 'ui' && m.kind === 'form-unload' ? { ...m, ...bad } : m,
			);
			const { form, output, runner } = await setup(false, start, '');
			await runner.run('OpenDialog');
			expect(await runner.run('CloseDialog')).toMatchObject({ ok: false, error: { number: 445 } });
			expect(form.snapshot().visible).toBe(true);
			expect(output).toEqual(['returned']);
		},
	);

	it('retains the visible state if the renderer refuses to close', async () => {
		let fail = true;
		const { form, runner, initial } = await setup(false, channel, '', (view) => {
			if (!view.visible && fail) throw new Error('Cannot close');
		});
		await runner.run('OpenDialog');
		await runner.run('Change');
		const prior = form.snapshot();
		expect(await runner.run('CloseDialog')).toMatchObject({ ok: false, error: { number: 440 } });
		expect(form.snapshot()).toEqual(prior);
		fail = false;
		expect((await runner.run('CloseDialog')).ok).toBe(true);
		expect(form.snapshot()).toEqual(initial);
	});

	it('requires an active host binding even for an otherwise valid request', async () => {
		const { runner, form } = await setup(false, channel, '');
		form.dispose();
		expect(await runner.run('CloseDialog')).toMatchObject({ ok: false, error: { number: 424 } });
	});

	it('discards old form notifications when Unload finishes', async () => {
		const start = () => {
			const inner = channel();
			return {
				...inner,
				postMessage(message) {
					if (message.type === 'reply' && message.ok && message.value?.t === 'boolean')
						return inner.postMessage({
							...message,
							events: [{ module: 'Details', event: 'Deactivate', args: [] }],
						});
					return inner.postMessage(message);
				},
			} satisfies VbaWorkerChannel;
		};
		const { runner, output } = await setup(
			false,
			start,
			source.replace('If attempts = 1 Then Cancel = 1', ''),
		);
		await runner.run('OpenDialog');
		expect(await runner.run('CloseDialog')).toMatchObject({ ok: true });
		expect(output).toEqual(['init', 'active', 'returned', 'True', 'inactive']);
	});

	it('rejects other lifecycle events sent instead of the modal dismissal sentinel', async () => {
		const start = () => {
			const inner = channel();
			return {
				...inner,
				postMessage(message) {
					if (
						message.type === 'reply' &&
						message.ok &&
						message.value?.t === 'string' &&
						message.value.v === 'UserForm_Deactivate'
					)
						return inner.postMessage({
							...message,
							value: { t: 'string', v: 'UserForm_Initialize' },
						});
					return inner.postMessage(message);
				},
			} satisfies VbaWorkerChannel;
		};
		const { runner, visible, form, output } = await setup(true, start);
		const result = runner.run('OpenDialog');
		await visible;
		expect(await form.hide()).toMatchObject({ ok: false, error: { number: 445 } });
		expect(await result).toMatchObject({ ok: false, error: { number: 445 } });
		expect(output).toEqual(['init', 'active']);
	});

	it('checks the form id and document name on the wire', () => {
		const request = { type: 'ui', kind: 'form-unload', module: 'Details', object: 'o1', call: 2 };
		expect(parseWorkerMessage(request)).toEqual(request);
		for (const extra of [{ module: 'X.Y' }, { object: null }, { object: 'x'.repeat(65) }])
			expect(() => parseWorkerMessage({ ...request, ...extra })).toThrow(VbaProtocolError);
	});

	it('keeps the lifecycle operation out of the UserForm member surface', async () => {
		const { objects, form } = await setup();
		await expect(
			objects.dispatch({
				object: form.documentObject.object.id!,
				op: 'call',
				member: 'Unload',
				args: [],
			}),
		).rejects.toMatchObject({ number: 438 });
	});
});
