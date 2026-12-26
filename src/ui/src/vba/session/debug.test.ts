import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { readVbaProject } from 'ooxml-core/vba';
import { afterEach, expect, it, vi } from 'vitest';
import { buildBasicPackage } from '../../../../core/vba/test-support/basic-package';
import { testVbaWorker } from '../__fixtures__/worker';
import {
	VBA_MACROS_EVENTS,
	VBA_TRUST_EVENTS,
	type OfficeUiVbaEditor,
	type OfficeUiVbaMacrosDialog,
} from '../index';
import type { OfficeUiVbaBasicPicker } from '../basic-picker';
import { VBA_EDITOR_EVENTS } from '../editor/editor-base';
import { VbaDocumentSession } from './index';

const fixture = resolve('../core/vba/__fixtures__/vba-excel.xlsm');
let session: VbaDocumentSession;
const macro = `Sub Main()
 Dim count As Long
 count = 6
 Increment count
 Debug.Print count
End Sub`;
const helper = `Public Sub Increment(ByRef n As Long)
 n = n + 1
End Sub`;

function create() {
	const start = vi.fn(() => testVbaWorker());
	const notices = document.createElement('div');
	document.body.append(notices);
	const onNotice = vi.fn();
	session = new VbaDocumentSession({
		product: 'excel',
		appName: 'Spreadsheet',
		dialogs: document.body,
		notices,
		fileName: () => 'Report',
		locale: () => 'en',
		readOnly: () => false,
		onChange: () => undefined,
		onNotice,
		startWorker: start,
	});
	const enable = () =>
		notices
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	return { start, enable, onNotice };
}

async function book(code = macro) {
	const h = create();
	const read = await readVbaProject(new Uint8Array(readFileSync(fixture)));
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	for (const module of read.project.modules())
		read.project.setModuleCode(module.name, 'Option Explicit');
	read.project.setModuleCode('Module1', code);
	const other = read.project.addModule('standard').name;
	read.project.setModuleCode(other, helper);
	await session.loadResult(async () => read);
	session.openEditor('Module1');
	const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
	await editor.updateComplete;
	await editor.codePane?.updateComplete;
	return { ...h, editor, other, read };
}

function key(editor: OfficeUiVbaEditor, key: string, options: KeyboardEventInit = {}) {
	return editor.dispatchEvent(
		new KeyboardEvent('keydown', {
			bubbles: true,
			cancelable: true,
			composed: true,
			key,
			...options,
		}),
	);
}

afterEach(() => {
	session.dispose();
	document.body.replaceChildren();
});

it('gates stepping on consent, maps hidden headers and enters an unopened module', async () => {
	const { editor, other, enable, start, onNotice } = await book();
	editor.codePane!.reveal(4);
	expect(key(editor, 'F8', { altKey: true })).toBe(true);
	expect(key(editor, 'F9')).toBe(false);
	key(editor, 'F8');
	expect(start).not.toHaveBeenCalled();
	expect(editor.debug.breakpoints).toEqual([{ module: 'Module1', line: 4 }]);
	enable();
	key(editor, 'F5');
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('breakpoint');
	expect(editor.debug.current).toMatchObject({
		module: 'Module1',
		line: 4,
		locals: [{ name: 'count', value: 6 }],
	});
	expect(editor.codePane!.readOnly).toBe(true);
	editor.debug.watch('count');
	key(editor, 'F8');
	await expect.poll(() => editor.debug.current?.module).toBe(other);
	await expect.poll(() => editor.codePane?.caret.line).toBe(2);
	expect(editor.debug.snapshot?.stack[1]).toMatchObject({ module: 'Module1', line: 4 });
	key(editor, 'F8', { shiftKey: true, ctrlKey: true });
	await expect.poll(() => editor.debug.current?.line).toBe(5);
	expect(editor.debug.current?.locals[0]?.value).toBe(7);
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.immediateLines.join('').trim()).toBe('7');
	expect(editor.debug.snapshot).toBeUndefined();
	expect(editor.debug.watches.get('count')).toBe('count');
	expect(start).toHaveBeenCalledOnce();
	expect(onNotice).not.toHaveBeenCalled();
	editor.dispatchEvent(
		new CustomEvent(VBA_EDITOR_EVENTS.sourceChange, {
			detail: { module: 'Module1', source: "' comment\n" + macro },
		}),
	);
	await editor.updateComplete;
	expect(editor.debug.breakpoints).toHaveLength(0);
});

const WATCHED = `Private calls As Long
Sub Main()
 Dim n As Long
 n = 4
 Probe n * 10
 Debug.Print calls
End Sub
Sub Probe(ByVal n As Long)
 n = n + 1
End Sub
Function Touch() As Long
 calls = calls + 1
End Function`;

/** The Locals and Watches tabs load when one is first shown. */
async function showWatches(editor: OfficeUiVbaEditor) {
	editor.renderRoot.querySelector<HTMLElement>('#tab-watches')!.click();
	await expect.poll(() => editor.renderRoot.querySelector('.watch-add')).not.toBeNull();
}

const rows = (editor: OfficeUiVbaEditor) =>
	Object.fromEntries(
		[...editor.renderRoot.querySelectorAll('#panel-watches tbody tr')].map((row) => [
			row.querySelector('th bdi')!.textContent,
			[...row.querySelectorAll('td')].map((cell) => cell.textContent?.trim()),
		]),
	);

it('evaluates expression watches in the selected frame on every pause', async () => {
	const { editor, enable, onNotice } = await book(WATCHED);
	enable();
	await showWatches(editor);
	// Watches can be typed before a run.
	for (const text of ['n + 1 > 5', ' ', 'calls', 'n / 0', 'TypeName(n)', 'n =']) {
		const form = editor.renderRoot.querySelector<HTMLFormElement>('.watch-add')!;
		const input = form.querySelector('input')!;
		expect(input.getAttribute('aria-label')).toBe('Expression');
		input.value = text;
		form.dispatchEvent(new Event('submit', { cancelable: true }));
		await editor.updateComplete;
	}
	expect(Object.keys(rows(editor))).toEqual(['n + 1 > 5', 'calls', 'n / 0', 'TypeName(n)', 'n =']);
	expect(rows(editor)['n + 1 > 5']).toEqual(['Out of scope', '']);
	editor.codePane!.reveal(5);
	key(editor, 'F9');
	key(editor, 'F5');
	await expect.poll(() => rows(editor)['n + 1 > 5']).toEqual(['False', 'Boolean']);
	expect(rows(editor)['calls']).toEqual(['0', 'Long']);
	expect(rows(editor)['TypeName(n)']).toEqual(['"Long"', 'String']);
	expect(rows(editor)['n / 0']![0]).toBe('Error 11: Division by zero');
	expect(rows(editor)['n =']![0]).toContain('This is not a single valid expression.');
	key(editor, 'F8');
	await expect.poll(() => rows(editor)['n + 1 > 5']).toEqual(['True', 'Boolean']);
	editor.debug.select(1);
	await expect.poll(() => rows(editor)['n + 1 > 5']).toEqual(['False', 'Boolean']);
	editor.renderRoot.querySelector<HTMLElement>('[aria-label="Remove watch for n ="]')!.click();
	await editor.updateComplete;
	expect(Object.keys(rows(editor))).not.toContain('n =');
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.immediateLines.join('').trim()).toBe('0');
	expect(onNotice).not.toHaveBeenCalled();
});

it('expands arrays, UDTs and objects in Locals, edits suspended variables inline and watches container expressions', async () => {
	const boxClass = `Public Label As String
Public Count As Long`;
	const inspectMacro = `Type Point
 X As Long
 Y As Long
End Type
Private total As Long
Sub Main()
 Dim n As Long
 Dim arr(1 To 3) As Long
 Dim pt As Point
 Dim box As Box
 Dim emptyObj As Box
 total = 10
 n = 5
 arr(1) = 11: arr(2) = 22: arr(3) = 33
 pt.X = 3: pt.Y = 4
 Set box = New Box
 box.Label = "init"
 box.Count = 2
 Stop
 Debug.Print CStr(total) & "|" & CStr(n) & "|" & CStr(arr(1)) & "|" & CStr(pt.X) & "|" & box.Label
End Sub`;
	const h = create();
	const read = await readVbaProject(new Uint8Array(readFileSync(fixture)));
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	for (const module of read.project.modules())
		read.project.setModuleCode(module.name, 'Option Explicit');
	const cls = read.project.addModule('class');
	read.project.renameModule(cls.name, 'Box');
	read.project.setModuleCode('Box', boxClass);
	read.project.setModuleCode('Module1', inspectMacro);
	await session.loadResult(async () => read);
	session.openEditor('Module1');
	const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
	await editor.updateComplete;
	await editor.codePane?.updateComplete;
	h.enable();

	editor.codePane!.reveal(7);
	key(editor, 'F5');
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('stop');
	const root = editor.renderRoot;
	const localRows = () =>
		Object.fromEntries(
			[...root.querySelectorAll('#panel-locals tbody tr')].map((row) => [
				row.getAttribute('data-path') ?? '',
				{
					name: row.querySelector('th bdi')?.textContent ?? '',
					value: row.querySelector('td bdi')?.textContent?.trim() ?? '',
					type: row.querySelectorAll('td')[1]?.textContent?.trim() ?? '',
					depth: row.getAttribute('data-depth'),
				},
			]),
		);

	await expect.poll(() => localRows()['arr']?.type).toBe('Long()');
	expect(localRows()['pt']?.type).toBe('Point');
	expect(localRows()['box']?.type).toBe('Box');
	expect(localRows()['emptyObj']).toMatchObject({ value: 'Nothing', type: 'Nothing' });

	// Expand array, UDT and class instance in Locals.
	root.querySelector<HTMLButtonElement>('#panel-locals [aria-label="Expand arr"]')!.click();
	root.querySelector<HTMLButtonElement>('#panel-locals [aria-label="Expand pt"]')!.click();
	root.querySelector<HTMLButtonElement>('#panel-locals [aria-label="Expand box"]')!.click();
	await editor.updateComplete;

	expect(localRows()['arr/(1)']).toMatchObject({
		name: '(1)',
		value: '11',
		type: 'Long',
		depth: '1',
	});
	expect(localRows()['arr/(3)']).toMatchObject({
		name: '(3)',
		value: '33',
		type: 'Long',
		depth: '1',
	});
	expect(localRows()['pt/X']).toMatchObject({ name: 'X', value: '3', type: 'Long', depth: '1' });
	expect(localRows()['box/Label']).toMatchObject({
		name: 'Label',
		value: '"init"',
		type: 'String',
		depth: '1',
	});

	// Edit scalar local and nested array/UDT/object members inline.
	const editInline = async (expr: string, nextValue: string) => {
		root.querySelector<HTMLButtonElement>(`#panel-locals [aria-label="Edit ${expr}"]`)!.click();
		await editor.updateComplete;
		const form = root.querySelector<HTMLFormElement>('#panel-locals .value-edit-form')!;
		const input = form.querySelector<HTMLInputElement>('input')!;
		input.value = nextValue;
		input.dispatchEvent(new Event('input', { bubbles: true }));
		form.dispatchEvent(new Event('submit', { cancelable: true }));
	};

	await editInline('n', '99');
	await expect.poll(() => localRows()['n']?.value).toBe('99');
	await editInline('arr(1)', '42');
	await expect.poll(() => localRows()['arr/(1)']?.value).toBe('42');
	await editInline('pt.X', '77');
	await expect.poll(() => localRows()['pt/X']?.value).toBe('77');
	await editInline('box.Label', '"edited"');
	await expect.poll(() => localRows()['box/Label']?.value).toBe('"edited"');

	// A runtime error during assignment displays an inline alert; Escape cancels editing.
	await editInline('n', '1 / 0');
	await expect
		.poll(() => root.querySelector('#panel-locals [role="alert"]')?.textContent)
		.toBe('Error 11: Division by zero');
	const editInput = root.querySelector<HTMLInputElement>('#panel-locals .value-edit-input')!;
	editInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
	await editor.updateComplete;
	expect(root.querySelector('#panel-locals .value-edit-form')).toBeNull();

	// Watch module variable, array expression, object field and expandable UDT via live evaluate.
	await showWatches(editor);
	for (const expr of ['total', 'arr(1) + arr(3)', 'pt', 'box.Label']) {
		const form = root.querySelector<HTMLFormElement>('.watch-add')!;
		const input = form.querySelector('input')!;
		input.value = expr;
		form.dispatchEvent(new Event('submit', { cancelable: true }));
		await editor.updateComplete;
	}
	await expect.poll(() => rows(editor)['total']).toEqual(['10', 'Long']);
	expect(rows(editor)['arr(1) + arr(3)']).toEqual(['75', 'Long']);
	expect(rows(editor)['box.Label']).toEqual(['"edited"', 'String']);
	expect(rows(editor)['pt']).toEqual(['', 'Point']);

	// Expand the watched UDT container in Watches.
	root.querySelector<HTMLButtonElement>('#panel-watches [aria-label="Expand pt"]')!.click();
	await editor.updateComplete;
	const watchMember = root.querySelector('#panel-watches tr[data-path="watch:pt/X"]');
	expect(watchMember?.querySelector('td bdi')?.textContent?.trim()).toBe('77');

	// Resume and verify the macro observes every edited value.
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.immediateLines.join('').trim()).toBe('10|99|42|77|edited');
	expect(h.onNotice).not.toHaveBeenCalled();
});

it('edits a breakpoint condition, pauses when it is True and explains one it cannot check', async () => {
	const { editor, enable } = await book(
		'Sub Main()\n Dim i As Long\n For i = 1 To 4\n  Debug.Print i\n Next\nEnd Sub',
	);
	enable();
	const root = editor.renderRoot;
	const field = () => root.querySelector<HTMLInputElement>('#panel-breakpoints input')!;
	const condition = async (text: string) => {
		field().value = text;
		field().dispatchEvent(new Event('change'));
		await editor.updateComplete;
	};
	editor.codePane!.reveal(4);
	const button = root.querySelector<HTMLButtonElement>('[data-tool="condition"]')!;
	expect(button.getAttribute('aria-label')).toBe('Edit Breakpoint Condition');
	button.click();
	await editor.updateComplete;
	await expect.poll(() => (root as ShadowRoot).activeElement).toBe(field());
	expect(field().getAttribute('aria-label')).toBe('Condition for Module1, line 4');
	await condition(' i = 3 ');
	expect(editor.debug.breakpoints).toEqual([{ module: 'Module1', line: 4, condition: 'i = 3' }]);
	// Asking again edits the same breakpoint.
	button.click();
	expect(editor.debug.breakpoints).toHaveLength(1);
	await editor.codePane!.updateComplete;
	expect(editor.codePane!.renderRoot.querySelectorAll('.number[data-condition]')).toHaveLength(1);
	key(editor, 'F5');
	await expect.poll(() => editor.debug.current?.locals[0]?.value).toBe(3);
	expect(editor.debug.snapshot?.conditionError).toBeUndefined();
	root.querySelector<HTMLElement>('#tab-breakpoints')!.click();
	await editor.updateComplete;
	expect(field().disabled).toBe(true);
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.immediateLines.join('').replace(/\s/g, '')).toBe('1234');
	await editor.updateComplete;
	await condition('missing > 1');
	key(editor, 'F5');
	await expect
		.poll(() => root.querySelector('[role="alert"]')?.textContent)
		.toContain('condition on line 4 could not be checked. missing is not available here');
	editor.dispatchEvent(new CustomEvent(VBA_EDITOR_EVENTS.reset));
	await expect.poll(() => editor.running).toBe(false);
	root.querySelector<HTMLElement>('#tab-breakpoints')!.click();
	await editor.updateComplete;
	await condition('');
	expect(editor.debug.breakpoints).toEqual([{ module: 'Module1', line: 4 }]);
	root.querySelector<HTMLElement>('[aria-label="Remove breakpoint from Module1, line 4"]')!.click();
	await editor.updateComplete;
	expect(root.querySelector('#panel-breakpoints')!.textContent).toContain('No breakpoints are set');
});

it('uses a condition as typed when a key runs the macro from its field', async () => {
	const { editor, enable } = await book(
		'Sub Main()\n Dim i As Long\n For i = 1 To 4\n  Debug.Print i\n Next\nEnd Sub',
	);
	enable();
	const root = editor.renderRoot;
	editor.codePane!.reveal(4);
	key(editor, 'F9');
	root.querySelector<HTMLElement>('#tab-breakpoints')!.click();
	await editor.updateComplete;
	const field = root.querySelector<HTMLInputElement>('#panel-breakpoints input')!;
	// No change event: the field still has focus when the key is pressed.
	for (const text of ['i', 'i ', 'i =', 'i = ', 'i = 3', 'i = 3 ']) {
		field.value = text;
		field.dispatchEvent(new Event('input'));
		await editor.updateComplete;
		expect(field.value).toBe(text);
	}
	const press = (name: string) =>
		field.dispatchEvent(
			new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true }),
		);
	press('F5');
	await expect.poll(() => editor.debug.current?.locals[0]?.value).toBe(3);
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	root.querySelector<HTMLElement>('#tab-breakpoints')!.click();
	await editor.updateComplete;
	const again = root.querySelector<HTMLInputElement>('#panel-breakpoints input')!;
	expect(again.value.trim()).toBe('i = 3');
	again.value = 'i = 2';
	again.dispatchEvent(new Event('input'));
	again.dispatchEvent(
		new KeyboardEvent('keydown', { key: 'F8', bubbles: true, composed: true, cancelable: true }),
	);
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('entry');
	key(editor, 'F5');
	await expect.poll(() => editor.debug.current?.locals[0]?.value).toBe(2);
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
});

it('keeps a watch that is typed but not added when the macro runs and pauses', async () => {
	const { editor, enable } = await book(WATCHED);
	enable();
	editor.codePane!.reveal(5);
	key(editor, 'F9');
	await showWatches(editor);
	const field = () => editor.renderRoot.querySelector<HTMLInputElement>('.watch-add input')!;
	field().value = 'n + 1';
	key(editor, 'F5');
	await expect.poll(() => editor.debug.current?.line).toBe(5);
	await editor.updateComplete;
	expect(field().value).toBe('n + 1');
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
});

it('prints Immediate lines in the selected frame of a paused macro', async () => {
	const { editor, enable, onNotice } = await book(WATCHED);
	enable();
	editor.codePane!.reveal(9);
	key(editor, 'F9');
	editor.codePane!.reveal(4);
	key(editor, 'F5');
	await expect.poll(() => editor.debug.current?.procedure).toBe('Probe');
	const send = (text: string) => {
		const input = editor.renderRoot.querySelector<HTMLTextAreaElement>(
			'.immediate-input textarea',
		)!;
		input.value = text;
		input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
	};
	const output = () => editor.immediateLines.map((line) => line.trim());
	send('?n + 2\n? TypeName(n)');
	await expect.poll(output).toEqual(['?n + 2', '? TypeName(n)', '42', 'Long']);
	editor.debug.select(1);
	editor.clearImmediate();
	send('?n + 2');
	await expect.poll(output).toEqual(['?n + 2', '6']);
	editor.clearImmediate();
	send('n = 9');
	await expect.poll(() => output().at(-1)).toContain('only prints');
	editor.clearImmediate();
	key(editor, 'F5');
	await expect.poll(() => editor.running).toBe(false);
	expect(output()).toEqual(['0']);
	expect(onNotice).not.toHaveBeenCalled();
});

it('cancels a suspended run on close and forgets watched names when a project is replaced', async () => {
	const { editor, enable, read, onNotice } = await book();
	enable();
	editor.codePane!.reveal(3);
	key(editor, 'F9');
	key(editor, 'F8');
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('entry');
	editor.debug.watch('count');
	editor.dispatchEvent(new CustomEvent(VBA_EDITOR_EVENTS.close));
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.debug.snapshot).toBeUndefined();
	expect(editor.immediateLines).toEqual([]);
	session.openEditor('Module1');
	editor.codePane!.reveal(3);
	key(editor, 'F5');
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('breakpoint');
	await session.loadResult(async () => read);
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.debug.current).toBeUndefined();
	expect(editor.debug.breakpoints).toHaveLength(0);
	expect(editor.debug.watches.size).toBe(0);
	expect(editor.immediateLines).toEqual([]);
	expect(onNotice).not.toHaveBeenCalled();
});

it('pauses an active macro on Ctrl+Break and resets without resuming the loop', async () => {
	const { editor, enable } = await book('Sub Main()\nDebug.Print "begin"\nDo\nLoop\nEnd Sub');
	enable();
	editor.codePane!.reveal(2);
	key(editor, 'F5');
	await expect.poll(() => editor.immediateLines.join('')).toContain('begin');
	key(editor, 'Pause', { ctrlKey: true });
	await expect.poll(() => editor.debug.snapshot?.reason).toBe('pause');
	editor.dispatchEvent(new CustomEvent(VBA_EDITOR_EVENTS.reset));
	await expect.poll(() => editor.running).toBe(false);
	expect(editor.debug.current).toBeUndefined();
});

it.each(['Option VBASupport 1', 'Option Explicit'])(
	'steps through selected read-only Basic modules under %s',
	async (option) => {
		const { enable, start, onNotice } = create();
		const bytes = await buildBasicPackage('spreadsheet', {
			Standard: {
				Entry: `${option}\nSub Report()\nDim price As Long\nprice = 33\nDebug.Print price\nEnd Sub`,
			},
		});
		session.bindBasic('spreadsheet', () => bytes);
		await session.chooseBasic('macros');
		const picker = document.querySelector<OfficeUiVbaBasicPicker>('office-ui-vba-basic-picker')!;
		await picker.updateComplete;
		await picker.choose!([picker.entries[0]!]);
		const dialog = document.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog')!;
		const step = () =>
			dialog.dispatchEvent(
				new CustomEvent(VBA_MACROS_EVENTS.stepInto, { detail: { macro: dialog.model.macros[0] } }),
			);
		step();
		expect(start).not.toHaveBeenCalled();
		enable();
		step();
		const editor = document.querySelector<OfficeUiVbaEditor>('office-ui-vba-editor')!;
		await expect.poll(() => editor.debug.current?.line).toBe(4);
		expect(editor.codePane?.readOnly).toBe(true);
		key(editor, 'F8', { shiftKey: true });
		await expect.poll(() => editor.debug.current?.line).toBe(5);
		expect(editor.debug.current?.locals[0]?.value).toBe(33);
		key(editor, 'F5');
		await expect.poll(() => editor.running).toBe(false);
		expect(editor.immediateLines.join('').trim()).toBe('33');
		expect(editor.codePane?.readOnly).toBe(true);
		expect(onNotice).not.toHaveBeenCalled();
	},
);
