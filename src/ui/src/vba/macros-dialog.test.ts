import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { demoMacros } from './__fixtures__/vba-fixtures';
import { defineVbaMacrosDialog, type OfficeUiVbaMacrosDialog } from './macros-dialog';
import {
	filterMacros,
	isVbaMacroName,
	isVbaModuleName,
	isVbaShortcut,
	macroLabel,
	macrosCommands,
	matchMacro,
	sortMacros,
} from './macros-model';
import { VBA_RESERVED_WORDS, isVbaReservedWord } from './reserved';
import { vbaTranslator, vbaUiStrings } from './strings/index';
import type { VbaMacrosModel } from './types';

beforeAll(() => defineVbaMacrosDialog());
afterEach(() => document.body.replaceChildren());

const t = vbaTranslator(vbaUiStrings('en'));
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

describe('macros model', () => {
	const { macros } = demoMacros();
	it('filters by prefix and matches exactly, ignoring case', () => {
		expect(filterMacros(macros, 're').map((m) => m.name)).toEqual(['Report', 'ResetTotals']);
		expect(filterMacros(macros, 'module2.').map((m) => m.name)).toEqual(['ResetTotals']);
		expect(filterMacros(macros, '')).toHaveLength(3);
		expect(matchMacro(macros, 'hello')?.qualifiedName).toBe('Module1.Hello');
		expect(matchMacro(macros, 'Module1.Report')?.name).toBe('Report');
		expect(matchMacro(macros, 'Hel')).toBeNull();
	});

	it('validates names and shortcut keys', () => {
		expect(isVbaMacroName('Foo_1')).toBe(true);
		expect(isVbaMacroName('Größe')).toBe(true);
		expect(isVbaMacroName('1abc')).toBe(false);
		expect(isVbaMacroName('a b')).toBe(false);
		expect(isVbaMacroName('a'.repeat(256))).toBe(false);
		// Reserved words and digits other than 0-9 are not names.
		for (const word of ['Sub', 'end', 'DIM', 'If', 'Next', 'Function'])
			expect(isVbaMacroName(word)).toBe(false);
		expect(isVbaMacroName('a²')).toBe(false);
		expect(isVbaMacroName('Ⅳ')).toBe(false);
		expect(isVbaMacroName('half½')).toBe(false);
		expect(isVbaMacroName('x١')).toBe(true);
		expect(isVbaModuleName('Module1')).toBe(true);
		expect(isVbaModuleName('Loop')).toBe(false);
		expect(isVbaModuleName('a'.repeat(32))).toBe(false);
		expect(isVbaModuleName('VBAProject', 'vbaproject')).toBe(false);
		expect(isVbaShortcut('')).toBe(true);
		expect(isVbaShortcut('K')).toBe(true);
		expect(isVbaShortcut('1')).toBe(false);
		expect(isVbaShortcut('ab')).toBe(false);
	});

	it('gives each command a state and a reason', () => {
		const model = demoMacros();
		const named = macrosCommands(model, 'Hello', t);
		expect([
			named.run.enabled,
			named.edit.enabled,
			named.delete.enabled,
			named.create.enabled,
		]).toEqual([true, true, true, false]);
		expect(named.create.reason).toBe(t('createNeedsNewName'));
		expect(named.stepInto).toEqual({ enabled: false, reason: t('stepIntoUnavailable') });
		const fresh = macrosCommands(model, 'NewMacro', t);
		expect([fresh.run.enabled, fresh.create.enabled]).toEqual([false, true]);
		expect(fresh.run.reason).toBeUndefined();
		expect(macrosCommands(model, '9bad', t).create.reason).toBe(t('invalidMacroName'));
		const disabled = macrosCommands(
			{ ...model, canRun: false, canEdit: false, disabledReason: 'Blocked.' },
			'Hello',
			t,
		);
		expect(disabled.run).toEqual({ enabled: false, reason: 'Blocked.' });
		expect(disabled.edit).toEqual({ enabled: false, reason: 'Blocked.' });
		const locked = macrosCommands(
			{ ...model, canEdit: false, editDisabledReason: 'Locked.' },
			'Hello',
			t,
		);
		expect(locked.run.enabled).toBe(true);
		expect(locked.delete.reason).toBe('Locked.');
	});
});

describe('reserved words', () => {
	it('lists the reserved words in lower case and finds them without case', () => {
		expect(VBA_RESERVED_WORDS.size).toBeGreaterThan(80);
		for (const word of VBA_RESERVED_WORDS) expect(word).toBe(word.toLowerCase());
		expect(isVbaReservedWord('WEND')).toBe(true);
		expect(isVbaReservedWord('Debug')).toBe(true);
		expect(isVbaReservedWord('Total')).toBe(false);
	});
});

describe('macros order and duplicate names', () => {
	const twins = demoMacros({
		macros: [
			{ name: 'zeta', qualifiedName: 'Module1.zeta', module: 'Module1' },
			{ name: 'Foo', qualifiedName: 'Module2.Foo', module: 'Module2' },
			{ name: 'Alpha', qualifiedName: 'Module1.Alpha', module: 'Module1' },
			{ name: 'Foo', qualifiedName: 'Module1.Foo', module: 'Module1' },
		],
	});
	it('sorts by name as Office does and qualifies a shared name', () => {
		const sorted = sortMacros(twins.macros);
		expect(sorted.map((macro) => macroLabel(macro, twins.macros))).toEqual([
			'Alpha',
			'Module1.Foo',
			'Module2.Foo',
			'zeta',
		]);
		const second = twins.macros[1]!;
		expect(matchMacro(twins.macros, 'Foo', second)).toBe(second);
		expect(matchMacro(twins.macros, 'Module2.Foo')).toBe(second);
	});

	it('runs, edits and deletes the entry picked, not the first of that name', () => {
		const { root, command, options, events } = mount(twins);
		expect(options()).toEqual(['Alpha', 'Module1.Foo', 'Module2.Foo', 'zeta']);
		(root.querySelectorAll('[role="option"]')[2] as HTMLElement).click();
		command('edit').click();
		expect(events[0]?.detail.macro).toMatchObject({ qualifiedName: 'Module2.Foo' });
	});
});

function mount(model: VbaMacrosModel = demoMacros(), locale = '') {
	const opener = document.body.appendChild(document.createElement('button'));
	opener.focus();
	const dialog = document.createElement('office-ui-vba-macros-dialog') as OfficeUiVbaMacrosDialog;
	dialog.model = model;
	if (locale) dialog.locale = locale;
	document.body.append(dialog);
	dialog.open = true;
	const root = dialog.shadowRoot!;
	const events: { type: string; detail: Record<string, unknown> }[] = [];
	for (const type of ['run', 'edit', 'create', 'delete', 'options-change', 'scope-change'])
		dialog.addEventListener(`office-vba-macro-${type}`, (event) =>
			events.push({ type, detail: (event as CustomEvent).detail }),
		);
	dialog.addEventListener('office-vba-macros-close', () =>
		events.push({ type: 'close', detail: {} }),
	);
	const name = root.querySelector('#name') as HTMLInputElement;
	const command = (id: string) => root.querySelector(`[data-command="${id}"]`) as HTMLButtonElement;
	const type = (text: string) => {
		name.value = text;
		name.dispatchEvent(new Event('input', { bubbles: true }));
	};
	const options = () => [...root.querySelectorAll('[role="option"]')].map((o) => o.textContent);
	return { dialog, root, name, command, type, options, events, opener };
}

describe('office-ui-vba-macros-dialog', () => {
	it('lists the macros, fills the name box and shows the description', () => {
		const { root, name, options } = mount();
		expect(name.value).toBe('Hello');
		expect(name.getAttribute('role')).toBe('combobox');
		expect(root.querySelector('[role="listbox"]')?.getAttribute('aria-label')).toBe('Macros');
		expect(options()).toEqual(['Hello', 'Report', 'ResetTotals']);
		expect(root.querySelector('[aria-selected="true"]')?.textContent).toBe('Hello');
		expect(root.querySelector('.description p')?.textContent).toBe('Says hello.');
		expect([...root.querySelectorAll('#scope option')].map((o) => o.textContent)).toEqual([
			'All Open Workbooks',
			'This Workbook',
		]);
	});

	it('filters as the name is typed and walks the list with the arrow keys', () => {
		const { root, name, type, options } = mount();
		type('Re');
		expect(options()).toEqual(['Report', 'ResetTotals']);
		key(name, 'ArrowDown');
		expect(name.value).toBe('Report');
		expect(name.getAttribute('aria-activedescendant')).toBe('macro-0');
		key(name, 'ArrowDown');
		expect(name.value).toBe('ResetTotals');
		expect(root.querySelector('.description p')?.textContent).toBe('Clears the totals.');
		type('zzz');
		expect(root.querySelector('.empty')?.textContent).toBe('There are no macros here.');
	});

	it('runs with Enter or the Run button and closes', () => {
		const { dialog, name, command, events } = mount();
		key(name, 'Enter');
		expect(events[0]).toEqual({
			type: 'run',
			detail: expect.objectContaining({
				name: 'Hello',
				scope: 'all',
				macro: expect.objectContaining({ qualifiedName: 'Module1.Hello' }),
			}),
		});
		expect(dialog.open).toBe(false);
		dialog.open = true;
		command('edit').click();
		expect(events.at(-1)?.type).toBe('edit');
	});

	it('creates only a new valid name, and says why not otherwise', () => {
		const { root, command, type, events } = mount();
		const create = command('create');
		expect(create.getAttribute('aria-disabled')).toBe('true');
		expect(root.getElementById(create.getAttribute('aria-describedby')!)?.textContent).toBe(
			t('createNeedsNewName'),
		);
		type('My Macro');
		expect(
			root.getElementById(command('create').getAttribute('aria-describedby')!)?.textContent,
		).toBe(t('invalidMacroName'));
		command('create').click();
		expect(events).toHaveLength(0);
		type('MyMacro');
		expect(command('create').hasAttribute('aria-disabled')).toBe(false);
		expect(command('run').disabled).toBe(true);
		command('create').click();
		expect(events[0]).toEqual({
			type: 'create',
			detail: expect.objectContaining({ name: 'MyMacro', macro: null }),
		});
	});

	it('keeps Step Into unavailable with its reason', () => {
		const { root, command, events } = mount();
		const step = command('step-into');
		expect(step.disabled).toBe(false);
		expect(step.getAttribute('aria-disabled')).toBe('true');
		expect(root.getElementById(step.getAttribute('aria-describedby')!)?.textContent).toBe(
			t('stepIntoUnavailable'),
		);
		step.click();
		expect(events).toHaveLength(0);
	});

	it('explains disabled macros, a locked project and a read-only document', () => {
		const { root, command } = mount(
			demoMacros({
				canRun: false,
				canEdit: false,
				disabledReason: 'Macros are disabled.',
				editDisabledReason: 'The document is read-only.',
			}),
		);
		expect(root.querySelector('.notice')?.textContent).toBe('Macros are disabled.');
		expect(command('run').getAttribute('aria-disabled')).toBe('true');
		expect(command('run').title).toBe('Macros are disabled.');
		for (const id of ['edit', 'create', 'delete', 'options'])
			expect(command(id).title, id).toBe('The document is read-only.');
	});

	it('asks before deleting', async () => {
		const { command, events } = mount();
		command('delete').click();
		await tick();
		const confirm = document
			.querySelector('office-ui-vba-macros-dialog')!
			.shadowRoot!.querySelector('office-ui-dialog')!
			.shadowRoot!.querySelector('office-ui-message-dialog')!;
		expect(confirm.shadowRoot!.querySelector('.message')?.textContent).toBe(
			'Do you want to delete the macro Hello?',
		);
		(confirm.shadowRoot!.querySelector('button.confirm') as HTMLButtonElement).click();
		await tick();
		expect(events[0]).toEqual({
			type: 'delete',
			detail: expect.objectContaining({ name: 'Hello' }),
		});
	});

	it('edits the shortcut key and description in Macro Options', () => {
		const { root, command, events } = mount();
		command('options').click();
		const shortcut = root.querySelector('#shortcut') as HTMLInputElement;
		expect(shortcut.value).toBe('h');
		expect(root.querySelector('#shortcut-prefix')?.textContent).toBe('Ctrl+');
		shortcut.value = '1';
		shortcut.dispatchEvent(new Event('input', { bubbles: true }));
		(root.querySelector('[data-command="options-ok"]') as HTMLButtonElement).click();
		expect(root.querySelector('#shortcut-error')?.textContent).toBe(t('invalidShortcut'));
		expect(events).toHaveLength(0);
		const field = root.querySelector('#shortcut') as HTMLInputElement;
		field.value = 'K';
		field.dispatchEvent(new Event('input', { bubbles: true }));
		expect(root.querySelector('#shortcut-prefix')?.textContent).toBe('Ctrl+Shift+');
		const description = root.querySelector('#options-description') as HTMLTextAreaElement;
		description.value = 'New text';
		description.dispatchEvent(new Event('input', { bubbles: true }));
		key(root.querySelector('#shortcut')!, 'Enter');
		expect(events[0]).toEqual({
			type: 'options-change',
			detail: expect.objectContaining({ shortcut: 'K', description: 'New text', name: 'Hello' }),
		});
		expect(
			(root.querySelector('office-ui-dialog.options-dialog') as HTMLElement & { open: boolean })
				.open,
		).toBe(false);
	});

	it('hides Options for products without macro options and reports the scope', () => {
		const { root, command, events } = mount(demoMacros({ hasOptions: false }));
		expect(command('options')).toBeNull();
		const scope = root.querySelector('#scope') as HTMLSelectElement;
		scope.value = 'this';
		scope.dispatchEvent(new Event('change', { bubbles: true }));
		expect(events[0]).toEqual({
			type: 'scope-change',
			detail: expect.objectContaining({ scope: 'this' }),
		});
	});

	it('closes on Cancel and Escape, and speaks the locale', () => {
		const { dialog, root, command, events } = mount(demoMacros(), 'es');
		expect(command('run').textContent).toBe('Ejecutar');
		expect(root.querySelector('label[for="name"]')?.textContent).toBe('Nombre de la macro:');
		command('cancel').click();
		expect(dialog.open).toBe(false);
		expect(events.at(-1)?.type).toBe('close');
		dialog.open = true;
		key(root.querySelector('#name')!, 'Escape');
		expect(dialog.open).toBe(false);
	});
	it('selects the first match while typing, and Down takes it', () => {
		const { root, name, type } = mount();
		type('re');
		const selected = () => root.querySelector('[role="option"][aria-selected="true"]')?.textContent;
		expect(selected()).toBe('Report');
		expect(name.getAttribute('aria-activedescendant')).toBe('macro-0');
		key(name, 'ArrowDown');
		expect(name.value).toBe('Report');
		key(name, 'ArrowDown');
		expect(name.value).toBe('ResetTotals');
	});
});
