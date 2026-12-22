import { afterEach, describe, expect, it } from 'vitest';
import { closeForms, setup, work } from './test-form';

afterEach(closeForms);

const FILL = `Sub UserForm_Initialize()
Cities.Clear
Cities.AddItem "a"
Debug.Print "filled"
End Sub`;
const again = (call: string) => `Public Sub Again()
Cities.AddItem "b"
${call}
End Sub`;

// VBA runs `UserForm_Initialize` like any procedure when code calls it.
describe('UserForm_Initialize called from code', () => {
	it.each(['UserForm_Initialize', 'Call UserForm_Initialize', 'Me.UserForm_Initialize'])(
		'clears a loaded form with %s',
		async (call) => {
			const { run, control } = await setup(
				work('Panel.Again\nPanel.Again'),
				`${again(call)}\nPrivate ${FILL}`,
			);
			expect(await run('Work')).toEqual(['filled', 'filled', 'filled']);
			expect(control('Cities').list).toEqual(['a']);
		},
	);

	it('runs from another module when it is not private, twice on a form not loaded', async () => {
		const { run } = await setup(work('Panel.UserForm_Initialize'), `Public ${FILL}`);
		expect(await run('Work')).toEqual(['filled', 'filled']);
		expect(await run('Work')).toEqual(['filled']);
	});

	it('stays out of reach of another module when it is private', async () => {
		const { run } = await setup(work('Panel.UserForm_Initialize'), `Private ${FILL}`);
		expect(typeof (await run('Work'))).toBe('number');
	});

	it('leaves a string and a comment with the name alone', async () => {
		const { run } = await setup(
			work('Panel.Again'),
			`${again('UserForm_Initialize\nDebug.Print "UserForm_Initialize" \' UserForm_Initialize')}
Private ${FILL}`,
		);
		expect(await run('Work')).toEqual(['filled', 'filled', 'UserForm_Initialize']);
	});

	it('shows the module as it is written in the list of procedures, errors and the debugger', async () => {
		const frames: string[][] = [];
		const { runner } = await setup(
			work('Panel.Again'),
			`${again('UserForm_Initialize: Note.Text = "x": Err.Raise 6')}
Private Sub UserForm_Initialize()
Note.Text = "y"
End Sub`,
			{
				onPause: (pause) => {
					frames.push(pause.stack.map((f) => `${f.procedure}:${f.line}:${f.column}`));
					return 'stepInto';
				},
			},
		);
		const result = await runner.run('Work', [], { breakOnEntry: true });
		expect(result).toMatchObject({
			ok: false,
			error: { number: 6, module: 'Panel', procedure: 'Again', line: 4, column: 39 },
		});
		expect(frames).toEqual([
			['Work:3:1'],
			['UserForm_Initialize:7:1', 'Work:3:1'],
			['Again:3:1', 'Work:3:1'],
			['Again:4:1', 'Work:3:1'],
			['UserForm_Initialize:7:1', 'Again:4:1', 'Work:3:1'],
			['Again:4:22', 'Work:3:1'],
			['Again:4:39', 'Work:3:1'],
		]);
		expect(JSON.stringify(frames)).not.toContain('FormInitialize_');
	});

	it('names the handler, not its stand-in, in an error it raises', async () => {
		const { runner } = await setup(
			work('Panel.Note.Text = "x"'),
			`${again('UserForm_Initialize')}
Private Sub UserForm_Initialize()
Err.Raise 6
End Sub`,
		);
		const { error } = await runner.run('Work');
		expect(error).toMatchObject({ number: 6, procedure: 'UserForm_Initialize', line: 7 });
	});
});
