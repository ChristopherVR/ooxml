import { createInterpreter } from 'vba-interpreter/interp';
import { EMPTY, hostClass } from 'vba-interpreter/runtime';
import { expect, it } from 'vitest';

type Options = Parameters<typeof createInterpreter>[0];
type HostEvents = ReturnType<NonNullable<Options['takeHostEvents']>>;

/**
 * The interpreter finds a control's handler by the event's prefix in any bound document module,
 * not only in a form. The controls on a sheet, page or slide depend on that; `WorkerSession`
 * and `VbaHostObjects` still allow a prefix on forms only.
 */
it('runs a control handler in the module of a sheet but not in a standard module', async () => {
	const lines: string[] = [];
	const queue: HostEvents[number][] = [];
	const click = (module: string, prefix?: string) =>
		queue.push({ module, ...(prefix ? { prefix } : {}), event: 'Click', args: [] });
	const code = (name: string) =>
		`Private Sub CommandButton1_Click()\nDebug.Print "${name} button"\nEnd Sub\n` +
		`Private Sub Worksheet_Click()\nDebug.Print "${name} sheet"\nEnd Sub`;
	const worksheet = hostClass({
		name: 'Worksheet',
		members: {
			Press: {
				call: async () => {
					click('Sheet1', 'CommandButton1');
					click('Sheet1', 'CommandButton2');
					click('Other', 'CommandButton1');
					click('Sheet1');
					return EMPTY;
				},
			},
		},
	});
	const sheet = { ...worksheet({}), async: true };
	const program = createInterpreter({
		modules: [
			{ name: 'Sheet1', kind: 'document', source: code('Sheet1') },
			{ name: 'Other', kind: 'standard', source: code('Other') },
			{ name: 'Main', kind: 'standard', source: 'Sub Go()\nSheet1.Press\nEnd Sub' },
		],
		documentObjects: { Sheet1: sheet },
		takeHostEvents: () => queue.splice(0),
		session: { debug: { print: (text) => lines.push(text.trim()) } },
	});
	expect(await program.run('Go')).toMatchObject({ ok: true });
	expect(lines).toEqual(['Sheet1 button', 'Sheet1 sheet']);
});
