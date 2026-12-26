import { afterEach, describe, expect, it } from 'vitest';
import { controlOwners } from './control-owners';
import { VbaHostObjects } from './host-objects';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import type { VbaHostEvent } from './protocol';
import { parsePageMessage } from './validate';
import { VbaProtocolError, type VbaWireObject } from './wire';

const runners: VbaRunner[] = [];
afterEach(() => {
	for (const each of runners.splice(0)) each.dispose();
});

const HANDLERS = `Private Sub CommandButton1_Click()
 Debug.Print "button"
End Sub
Private Sub Name_Box_Change()
 Debug.Print "changed"
End Sub
Private Sub Name_Box_DblClick()
 Debug.Print "double"
End Sub
Private Sub Range_Click()
 Debug.Print "range"
End Sub
Private Sub Worksheet_Change()
 Debug.Print "sheet"
End Sub`;

/** Two sheets with the same handlers; a macro presses a control through a member of its sheet. */
async function setup(
	controls: Record<string, readonly string[]>,
	code = HANDLERS,
	forged?: VbaHostEvent,
) {
	const objects = new VbaHostObjects();
	objects.defineClass({
		name: 'Worksheet',
		members: [
			{ name: 'Range', get: true },
			{ name: 'Press', call: true, params: ['Control', 'EventName'] },
		],
	});
	const text = (value: unknown) => (value as { v: string }).v;
	const sheet = (): VbaWireObject => {
		const object: VbaWireObject = objects.add('Worksheet', {
			call: (_member, [control, event]) => {
				objects.notifyControl(object, text(control), text(event) as 'Click');
				return undefined;
			},
		});
		return object;
	};
	const lines: string[] = [];
	let receive: ((data: unknown) => void) | undefined;
	const runner = new VbaRunner({
		start: () => {
			const worker = channel();
			const real = {
				...worker,
				onMessage(listener: (data: unknown) => void) {
					receive = listener;
					return worker.onMessage(listener);
				},
			};
			if (!forged) return real;
			return {
				...real,
				postMessage: (message) =>
					real.postMessage(
						message.type === 'reply' && message.ok ? { ...message, events: [forged] } : message,
					),
			};
		},
		objects,
		debug: (line) => lines.push(line.trim()),
	});
	runners.push(runner);
	const sheets = ['Sheet1', 'Sheet2'];
	const loaded = await runner.load({
		modules: [
			...sheets.map((name) => ({ name, kind: 'document' as const, source: code })),
			{
				name: 'Main',
				kind: 'standard',
				source: `Sub Go()
 Sheet1.Press "CommandButton1", "Click"
 Debug.Print "next"
 Sheet1.Press "NAME_BOX", "Change"
 Sheet1.Press "Name_Box", "DblClick"
 Sheet1.Press "CommandButton2", "Click"
 Sheet2.Press "CommandButton1", "Click"
End Sub
Private Sub CommandButton1_Click()
 Debug.Print "standard"
End Sub`,
			},
		],
		// VBA names ignore case, so a binding may spell its module in another one.
		documentObjects: sheets.map((module) => ({
			module: module.toUpperCase(),
			object: sheet(),
			...(controls[module] ? { controls: controls[module] } : {}),
		})),
	});
	expect(loaded.diagnostics).toEqual([]);
	/** Has the runner stop its Worker, as for any message that is none of the protocol. */
	const stop = () => receive!({ type: 'nonsense' });
	return { runner, lines, stop };
}

describe('controls of a document module', () => {
	it('raises the events of declared controls only, before the next statement', async () => {
		const { runner, lines } = await setup({ Sheet1: ['CommandButton1', 'Name_Box'] });
		expect(await runner.run('Go')).toMatchObject({ ok: true });
		expect(lines).toEqual(['button', 'next', 'changed']);
	});

	it('runs the handler of a control the user acted on', async () => {
		const { runner, lines } = await setup({ Sheet1: ['CommandButton1', 'Name_Box', 'Range'] });
		const fire = (...args: Parameters<VbaRunner['fireControl']>) => runner.fireControl(...args);
		expect(await fire('sheet1', 'commandbutton1', 'Click')).toMatchObject({ ok: true });
		expect(lines).toEqual(['button']);
		for (const [module, control, event] of [
			['Sheet1', 'CommandButton1', 'Change'],
			['Sheet1', 'Name_Box', 'DblClick'],
			['Sheet1', 'Range', 'Click'],
			['Sheet1', 'Worksheet', 'Change'],
			['Sheet1', 'CommandButton2', 'Click'],
			['Sheet2', 'CommandButton1', 'Click'],
			['Main', 'CommandButton1', 'Click'],
		] as const)
			expect(await fire(module, control, event as 'Click')).toEqual({
				status: 'completed',
				ok: true,
			});
		expect(lines).toEqual(['button']);
	});

	it.each([
		['Sheet1', 'CommandButton2', 'Click', 438],
		['Sheet2', 'CommandButton1', 'Click', 445],
		['Main', 'CommandButton1', 'Click', 445],
	] as const)(
		'checks an event of %s.%s in the Worker too',
		async (module, prefix, event, number) => {
			const { runner, lines } = await setup({ Sheet1: ['CommandButton1'] }, HANDLERS, {
				module,
				prefix,
				event,
				args: [],
			});
			expect(await runner.run('Go')).toMatchObject({ ok: false, error: { number } });
			expect(lines).toEqual([]);
		},
	);

	it('stops a control that raises its own event forever', async () => {
		const { runner } = await setup(
			{ Sheet1: ['CommandButton1'] },
			`Private Sub CommandButton1_Click()
 Me.Press "CommandButton1", "Click"
End Sub`,
		);
		const result = await runner.fireControl('Sheet1', 'CommandButton1', 'Click');
		expect(result.ok).toBe(false);
		expect((await runner.run('Main.CommandButton1_Click')).ok).toBe(true);
	});
});

it('finds no handler, and raises no error, after the Worker was stopped', async () => {
	const { runner, lines, stop } = await setup(
		{ Sheet1: ['CommandButton1', 'Box'] },
		`Private Sub CommandButton1_Click()
 Debug.Print "button"
End Sub`,
	);
	expect((await runner.fireControl('Sheet1', 'CommandButton1', 'Click')).ok).toBe(true);
	stop();
	expect(await runner.fireControl('Sheet1', 'Box', 'Click')).toEqual({
		status: 'completed',
		ok: true,
	});
	expect((await runner.fireControl('Sheet1', 'CommandButton1', 'Click')).ok).toBe(true);
	expect(lines).toEqual(['button', 'button']);
});

describe('controlOwners', () => {
	const request = (
		controls: readonly string[],
		cls = 'Worksheet',
		kind: 'document' | 'standard' = 'document',
	) => ({
		modules: [{ name: 'Sheet1', kind, source: '' }],
		classes: [{ name: cls, members: [{ name: 'Range', get: true }] }],
		documentObjects: [
			{ module: 'SHEET1', object: { t: 'object', id: 'o1', class: cls } as const, controls },
		],
	});
	const names = (...args: Parameters<typeof request>) => [
		...(controlOwners(request(...args))
			.get('Sheet1')
			?.values() ?? []),
	];

	it('leaves out names that cannot be told apart, without an error', () => {
		expect(
			names([
				'Go',
				'range',
				'Worksheet',
				'Twice',
				'TWICE',
				'twice',
				'1st',
				'a b',
				'',
				'x'.repeat(41),
				'Schaltfläche1',
			]),
		).toEqual(['Go', 'Schaltfläche1']);
		expect(names(Array.from({ length: 300 }, (_, i) => `B${i}`))).toHaveLength(256);
	});

	it('gives controls to document modules only', () => {
		expect(names(['Go'], 'Worksheet', 'standard')).toEqual([]);
		// A form declares its controls through its class.
		expect(names(['Go'], 'UserForm')).toEqual([]);
		const twice = request(['Go']);
		twice.documentObjects.push(twice.documentObjects[0]!);
		expect(controlOwners(twice).size).toBe(0);
	});
});

it('refuses control messages out of bounds', () => {
	const reply = (event: Record<string, unknown>) =>
		parsePageMessage({
			type: 'reply',
			call: 1,
			ok: true,
			events: [{ module: 'Sheet1', prefix: 'Box', event: 'GotFocus', args: [], ...event }],
		});
	expect(reply({})).toMatchObject({ events: [{ prefix: 'Box', event: 'GotFocus' }] });
	for (const bad of [
		{ event: 'DblClick' },
		{ event: 'Open' },
		{ prefix: 'a b' },
		{ prefix: 'x'.repeat(41) },
		{ args: [{ t: 'integer', v: 1 }] },
		{ modal: true, event: 'Activate' },
	])
		expect(() => reply(bad)).toThrow(VbaProtocolError);
});
