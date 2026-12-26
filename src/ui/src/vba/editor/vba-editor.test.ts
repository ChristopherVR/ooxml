import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { demoHighlighter, demoProject } from '../__fixtures__/vba-fixtures';
import type { OfficeUiVbaCodePane } from './code-pane';
import { IMMEDIATE_LINE_LENGTH } from './editor-immediate';
import { IMMEDIATE_LINES, defineVbaEditor, type OfficeUiVbaEditor } from './vba-editor';

beforeAll(() => defineVbaEditor());
afterEach(() => document.body.replaceChildren());

const key = (el: Element, k: string, init: KeyboardEventInit = {}) =>
	el.dispatchEvent(
		new KeyboardEvent('keydown', {
			key: k,
			bubbles: true,
			composed: true,
			cancelable: true,
			...init,
		}),
	);
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

function mount(project = demoProject()) {
	const editor = document.createElement('office-ui-vba-editor') as OfficeUiVbaEditor;
	editor.project = project;
	editor.highlighter = demoHighlighter;
	document.body.append(editor);
	const root = editor.shadowRoot!;
	const events: { type: string; detail: Record<string, unknown> }[] = [];
	for (const type of [
		'source-change',
		'module-insert',
		'module-remove',
		'module-rename',
		'run',
		'reset',
		'editor-close',
	])
		editor.addEventListener(`office-vba-${type}`, (event) =>
			events.push({ type, detail: (event as CustomEvent).detail }),
		);
	const tool = (id: string) => root.querySelector(`[data-tool="${id}"]`) as HTMLButtonElement;
	const pane = () => editor.codePane as OfficeUiVbaCodePane;
	return { editor, root, events, tool, pane };
}

describe('office-ui-vba-editor', () => {
	it('opens the first code module beside the explorer and properties', () => {
		const { root, pane } = mount();
		expect(root.querySelector('#title')?.textContent).toBe('Visual Basic Editor - VBAProject');
		expect(root.querySelector('.window')?.getAttribute('role')).toBe('region');
		expect(pane().dataset.module).toBe('Module1');
		expect(root.querySelector('#properties-title')?.textContent).toBe('Properties - Module1');
		expect((root.querySelector('#module-name') as HTMLInputElement).value).toBe('Module1');
		expect(root.querySelector('[role="toolbar"]')?.getAttribute('aria-label')).toBe('Standard');
		expect(
			[...root.querySelectorAll('.tool')].filter((t) => (t as HTMLElement).tabIndex === 0),
		).toHaveLength(1);
	});

	it('runs the procedure at the caret with F5 and offers Reset while running', () => {
		const { editor, events, tool, pane } = mount();
		pane().reveal(9);
		const parentKeydown = vi.fn();
		const parentListener = new AbortController();
		document.body.addEventListener('keydown', parentKeydown, { signal: parentListener.signal });
		key(pane(), 'F5');
		parentListener.abort();
		expect(parentKeydown).not.toHaveBeenCalled();
		expect(events[0]).toEqual({ type: 'run', detail: { module: 'Module1', procedure: 'CountTo' } });
		expect(tool('reset').disabled).toBe(true);
		editor.running = true;
		expect(tool('run').disabled).toBe(true);
		tool('reset').click();
		expect(events.at(-1)?.type).toBe('reset');
	});

	it('reports edits with the module id and the source', () => {
		const { events, pane } = mount();
		pane().replace(0, 0, "' note\n");
		expect(events[0]?.type).toBe('source-change');
		expect(events[0]?.detail.module).toBe('Module1');
		expect(String(events[0]?.detail.source).startsWith("' note\r\n")).toBe(true);
	});

	it('inserts modules, asks before removing and never removes a document module', async () => {
		const { editor, root, events, tool } = mount();
		tool('insert-module').click();
		tool('insert-class').click();
		expect(events.map((e) => e.detail.kind)).toEqual(['standard', 'class']);
		tool('remove').click();
		await tick();
		const confirm = root.querySelector('office-ui-message-dialog')!;
		expect(confirm.shadowRoot!.querySelector('.message')?.textContent).toBe(
			'Do you want to remove Module1? Its code is deleted.',
		);
		(confirm.shadowRoot!.querySelector('button.confirm') as HTMLButtonElement).click();
		await tick();
		expect(events.at(-1)).toEqual({ type: 'module-remove', detail: { module: 'Module1' } });
		editor.openModule('Sheet1');
		expect(tool('remove').disabled).toBe(true);
		expect(tool('remove').title).toBe('A document module cannot be removed.');
	});

	it('renames through the (Name) property and rejects bad or taken names', () => {
		const { root, events } = mount();
		const field = () => root.querySelector('#module-name') as HTMLInputElement;
		const commit = (value: string) => {
			field().value = value;
			field().dispatchEvent(new Event('input', { bubbles: true }));
			key(field(), 'Enter');
		};
		commit('2bad');
		expect(root.querySelector('#module-name-error')?.textContent).toContain('start with a letter');
		expect(field().getAttribute('aria-invalid')).toBe('true');
		commit('counter');
		expect(root.querySelector('#module-name-error')?.textContent).toBe(
			'The name counter is already in use.',
		);
		commit('Sub');
		expect(root.querySelector('#module-name-error')?.textContent).toContain('start with a letter');
		commit('vbaproject');
		expect(root.querySelector('#module-name-error')?.textContent).toBe(
			'The name vbaproject is already in use.',
		);
		commit('Helpers');
		expect(events).toEqual([
			{ type: 'module-rename', detail: { module: 'Module1', name: 'Helpers' } },
		]);
	});

	it('shows a locked project as unviewable and a read-only one without changes', () => {
		const locked = mount(demoProject({ locked: true }));
		expect(locked.root.querySelector('.notice strong')?.textContent).toBe('Project is unviewable');
		expect(locked.root.querySelector('office-ui-vba-code-pane')).toBeNull();
		expect(locked.tool('insert-module').disabled).toBe(true);
		document.body.replaceChildren();
		const readOnly = mount(demoProject({ readOnly: true, readOnlyReason: 'Signed project.' }));
		expect(readOnly.root.querySelector('.banner')?.textContent).toBe('Signed project.');
		expect(readOnly.pane().readOnly).toBe(true);
		expect(readOnly.tool('insert-module').disabled).toBe(true);
		expect((readOnly.root.querySelector('#module-name') as HTMLInputElement).readOnly).toBe(true);
	});

	it('streams Debug.Print output into the Immediate window, keeping 200 lines', () => {
		const { editor, root } = mount();
		const log = () => root.querySelector('.immediate-log')!;
		const lines = () => [...log().children].map((line) => line.textContent);
		expect(log().getAttribute('role')).toBe('log');
		editor.appendImmediate('1\r\n');
		const first = log().firstElementChild;
		editor.appendImmediate('2\n3\n');
		expect(lines()).toEqual(['1', '2', '3']);
		// Output is appended: the lines already there stay (a screen reader hears only the new ones).
		expect(log().firstElementChild).toBe(first);
		for (let i = 0; i < 300; i++) editor.appendImmediate(`line ${i}\n`);
		expect(log().childElementCount).toBe(IMMEDIATE_LINES);
		expect(lines().at(-1)).toBe('line 299');
		expect(editor.immediateLines).toHaveLength(IMMEDIATE_LINES);
		editor.appendImmediate('x'.repeat(5000));
		expect(lines().at(-1)).toBe(`${'x'.repeat(IMMEDIATE_LINE_LENGTH)}\u2026`);
		(root.querySelector('.clear') as HTMLButtonElement).click();
		expect(log().childElementCount).toBe(0);
	});

	it('sends Immediate statements to the host, echoes them and recalls them', () => {
		const { editor, root } = mount();
		const sent: string[] = [];
		editor.addEventListener('office-vba-immediate', (event) =>
			sent.push((event as CustomEvent<{ text: string }>).detail.text),
		);
		const input = root.querySelector('.immediate-input textarea') as HTMLTextAreaElement;
		expect(input.getAttribute('aria-label')).toBe('Immediate statement');
		input.value = '?1 + 1';
		key(input, 'Enter');
		expect(sent).toEqual(['?1 + 1']);
		expect(input.value).toBe('');
		expect(root.querySelector('.immediate-log .echo')?.textContent).toBe('?1 + 1');
		key(input, 'ArrowUp');
		expect(input.value).toBe('?1 + 1');
		key(input, 'ArrowDown');
		expect(input.value).toBe('');
		// Shift+Enter and Ctrl+Enter add a line; arrows recall only past the first and last line.
		input.value = '?1';
		expect(key(input, 'Enter', { shiftKey: true })).toBe(true);
		input.setSelectionRange(2, 2);
		key(input, 'Enter', { ctrlKey: true });
		expect([input.value, Number(input.rows), sent.length]).toEqual(['?1\n', 2, 1]);
		key(input, 'ArrowUp');
		expect(input.value).toBe('?1\n');
		input.value = '?1\n?2';
		key(input, 'Enter');
		expect(sent.at(-1)).toBe('?1\n?2');
		expect([input.value, Number(input.rows)]).toEqual(['', 1]);
		key(input, 'ArrowUp');
		expect([input.value, Number(input.rows)]).toEqual(['?1\n?2', 2]);
		key(input, 'ArrowDown');
		editor.immediateDisabledReason = 'No runtime is connected.';
		expect(input.readOnly).toBe(true);
		expect(input.getAttribute('aria-disabled')).toBe('true');
		expect(root.querySelector('#immediate-reason')?.textContent).toBe('No runtime is connected.');
		input.value = 'Debug.Print 1';
		key(input, 'Enter');
		expect(sent).toHaveLength(2);
	});

	it('resizes the side and the bottom with splitters, and hides the bottom panel', () => {
		const { root } = mount();
		const [side, bottom] = [...root.querySelectorAll<HTMLElement>('[role="separator"].splitter')];
		const window = root.querySelector('.window') as HTMLElement;
		expect(side?.getAttribute('aria-orientation')).toBe('vertical');
		expect(side?.getAttribute('aria-valuenow')).toBe('256');
		key(side!, 'ArrowRight');
		expect(side?.getAttribute('aria-valuenow')).toBe('272');
		expect(window.getAttribute('style')).toContain('--_side: 272px');
		key(side!, 'End');
		expect(side?.getAttribute('aria-valuenow')).toBe(side?.getAttribute('aria-valuemax'));
		expect(bottom?.getAttribute('aria-orientation')).toBe('horizontal');
		key(bottom!, 'ArrowUp', { shiftKey: true });
		expect(bottom?.getAttribute('aria-valuenow')).toBe('208');
		const collapse = root.querySelector('.collapse') as HTMLButtonElement;
		expect(collapse.getAttribute('aria-expanded')).toBe('true');
		collapse.click();
		expect(collapse.getAttribute('aria-expanded')).toBe('false');
		expect(collapse.getAttribute('aria-label')).toBe('Show panel');
		expect(root.querySelector('#panel-immediate')?.hasAttribute('hidden')).toBe(true);
		expect(root.querySelectorAll('.splitter.horizontal')).toHaveLength(0);
		(root.querySelector('#tab-errors') as HTMLButtonElement).click();
		expect(root.querySelector('#panel-errors')?.hasAttribute('hidden')).toBe(false);
	});

	it('leaves F5 and F6 to the Remove confirmation while it is open', async () => {
		const { root, events, tool } = mount();
		tool('remove').click();
		await tick();
		const confirm = root.querySelector('office-ui-message-dialog')!;
		const button = confirm.shadowRoot!.querySelector('button.cancel') as HTMLButtonElement;
		key(button, 'F5');
		key(button, 'F6');
		expect(events.filter((event) => event.type === 'run')).toEqual([]);
		button.click();
		await tick();
	});

	it('opens a module at its top, and redraws for a keystroke only when undo changes', () => {
		const { editor, pane } = mount();
		editor.openModule('Sheet1');
		expect(pane().caret).toEqual({ line: 1, column: 1 });
		editor.openModule('Module1');
		const render = vi.spyOn(editor as unknown as { render(): unknown }, 'render');
		pane().replace(0, 0, 'a');
		expect(render).toHaveBeenCalledTimes(1);
		pane().replace(1, 1, 'b');
		expect(render).toHaveBeenCalledTimes(1);
		render.mockRestore();
	});

	it('caps the error list and names unknown severities as errors', () => {
		const project = demoProject();
		const module = project.modules.find((item) => item.id === 'Module1')!;
		const diagnostics = Array.from({ length: 250 }, (_, index) => ({
			message: `Problem ${index}`,
			line: 1,
			column: 1,
			severity: (index === 0 ? 'fatal' : 'warning') as 'error',
		}));
		const { root } = mount({
			...project,
			modules: project.modules.map((item) => (item === module ? { ...item, diagnostics } : item)),
		});
		(root.querySelector('#tab-errors') as HTMLButtonElement).click();
		expect(root.querySelectorAll('.problem')).toHaveLength(200);
		expect(root.querySelector('.problem .severity')?.textContent).toBe('Error');
		expect(root.querySelector('.problems .more')?.textContent).toBe(
			'50 more problems are not listed.',
		);
	});

	it('lists problems and jumps to one', () => {
		const { root, pane } = mount();
		const tab = root.querySelector('#tab-errors') as HTMLButtonElement;
		expect(tab.textContent).toBe('Errors (1)');
		tab.click();
		const problems = [...root.querySelectorAll<HTMLButtonElement>('.problem')];
		expect(problems.map((p) => p.textContent)).toEqual([
			'ErrorModule1: Line 16, column 9Compile error: Expected: expression',
			'WarningModule1: Line 16, column 5Variable not defined: x',
		]);
		problems[0]!.click();
		expect(pane().caret).toEqual({ line: 16, column: 9 });
	});

	it('moves between regions with F6 and between tabs with the arrow keys', () => {
		const { root, pane } = mount();
		pane().focusCode();
		key(pane(), 'F6');
		expect(root.activeElement?.closest('.bottom')).not.toBeNull();
		const immediate = root.querySelector('#tab-immediate') as HTMLButtonElement;
		immediate.focus();
		key(immediate, 'ArrowRight');
		expect(root.activeElement?.id).toBe('tab-errors');
		expect(root.querySelector('#panel-errors')?.hasAttribute('hidden')).toBe(false);
		key(root.activeElement!, 'F6');
		expect(root.activeElement?.closest('.toolbar')).not.toBeNull();
		key(root.activeElement!, 'F6');
		expect(root.activeElement?.localName).toBe('office-ui-vba-project-tree');
	});

	it('is a modal dialog on request: Escape closes it and focus goes back', () => {
		const opener = document.body.appendChild(document.createElement('button'));
		opener.focus();
		const { editor, root, events } = mount();
		editor.modal = true;
		expect(root.querySelector('.window')?.getAttribute('role')).toBe('dialog');
		expect(root.querySelector('.window')?.getAttribute('aria-modal')).toBe('true');
		const close = root.querySelector('.title .close') as HTMLButtonElement;
		close.focus();
		key(close, 'Escape');
		expect(events.at(-1)?.type).toBe('editor-close');
		editor.modal = false;
		expect(document.activeElement).toBe(opener);
	});

	it('speaks the locale', () => {
		const { editor, root, tool } = mount();
		editor.locale = 'fr';
		expect(root.querySelector('#title')?.textContent).toBe('Éditeur Visual Basic - VBAProject');
		expect(tool('run').textContent).toBe('Exécuter Sub');
		expect(root.querySelector('#tab-immediate')?.textContent).toBe('Exécution');
	});

	it('expands container variables, edits values inline and keeps modal open on Escape', async () => {
		const { editor, root, events } = mount({ ...demoProject(), canDebug: true });
		editor.modal = true;
		let currentCount = 5;
		const inspect = vi.fn(async () => [
			{ name: 'count', vt: 3, value: currentCount, typeName: 'Long' },
			{
				name: 'items',
				vt: 8195,
				value: null,
				typeName: 'Variant/Long(1 To 3)',
				members: [{ name: '(1)', vt: 3, value: 10, typeName: 'Long' }],
				membersTruncated: true as const,
			},
		]);
		const assign = vi.fn(async (statement: string) => {
			if (statement === 'count = bad')
				return { error: { reason: 'syntax' as const, description: 'Expected expression' } };
			currentCount = 42;
			return { value: { vt: 0, value: null, typeName: 'Empty' } };
		});
		const reader = {
			evaluate: vi.fn(async () => []),
			print: vi.fn(async () => undefined),
			inspect,
			assign,
		};
		editor.debug.start(new Map([['module1', 0]]), true);
		const ac = new AbortController();
		const held = editor.debug.hold(
			{
				reason: 'entry',
				stack: [
					{
						module: 'Module1',
						procedure: 'CountTo',
						line: 9,
						column: 1,
						locals: [{ name: 'count', vt: 3, value: 5 }],
					},
				],
			},
			ac.signal,
			reader,
		);
		await expect
			.poll(() => root.querySelector('#panel-locals [aria-label="Expand items"]'))
			.not.toBeNull();
		const expandBtn = root.querySelector<HTMLButtonElement>(
			'#panel-locals [aria-label="Expand items"]',
		)!;
		expect(expandBtn.getAttribute('aria-expanded')).toBe('false');
		expandBtn.click();
		await editor.updateComplete;
		expect(root.querySelector('#panel-locals tr[data-path="items/(1)"] td bdi')?.textContent).toBe(
			'10',
		);
		expect(root.querySelector('#panel-locals .members-truncated')?.textContent).toContain(
			'Only the first items are shown.',
		);

		// Start editing count, trigger an error, then press Escape (must not close modal editor).
		root.querySelector<HTMLButtonElement>('#panel-locals [aria-label="Edit count"]')!.click();
		await editor.updateComplete;
		const form = () => root.querySelector<HTMLFormElement>('#panel-locals .value-edit-form')!;
		const input = () => form().querySelector<HTMLInputElement>('input')!;
		expect(input().value).toBe('5');
		input().value = 'bad';
		input().dispatchEvent(new Event('input', { bubbles: true }));
		form().dispatchEvent(new Event('submit', { cancelable: true }));
		await expect
			.poll(() => root.querySelector('#panel-locals [role="alert"]')?.textContent)
			.toContain('This is not a single valid expression.');
		key(input(), 'Escape');
		await editor.updateComplete;
		expect(root.querySelector('#panel-locals .value-edit-form')).toBeNull();
		expect(events.filter((e) => e.type === 'editor-close')).toEqual([]);

		// Apply a valid edit and verify refresh.
		root.querySelector<HTMLButtonElement>('#panel-locals [aria-label="Edit count"]')!.click();
		await editor.updateComplete;
		input().value = '42';
		input().dispatchEvent(new Event('input', { bubbles: true }));
		form().dispatchEvent(new Event('submit', { cancelable: true }));
		await expect
			.poll(() => root.querySelector('#panel-locals tr[data-path="count"] td bdi')?.textContent)
			.toBe('42');
		expect(assign).toHaveBeenCalledWith('count = 42', 0);

		editor.debug.resume('continue');
		await held;
		editor.debug.end();
	});
});
