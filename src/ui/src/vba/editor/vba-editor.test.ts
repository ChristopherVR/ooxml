import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { demoHighlighter, demoProject } from '../__fixtures__/vba-fixtures';
import type { OfficeUiVbaCodePane } from './code-pane';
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
		key(pane(), 'F5');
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
		expect(log().getAttribute('role')).toBe('log');
		editor.appendImmediate('1\r\n');
		editor.appendImmediate('2\n3\n');
		expect(log().textContent).toBe('1\n2\n3');
		for (let i = 0; i < 300; i++) editor.appendImmediate(`line ${i}\n`);
		expect(log().textContent?.split('\n')).toHaveLength(IMMEDIATE_LINES);
		(root.querySelector('.clear') as HTMLButtonElement).click();
		expect(log().textContent).toBe('');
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
});
