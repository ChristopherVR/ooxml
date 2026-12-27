import { afterEach, expect, it, vi } from 'vitest';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';

afterEach(() => {
	// A dialog control can hold focus inside a nested shadow root; happy-dom's `activeElement`
	// throws when that tree is removed while still focused.
	let active = document.activeElement;
	while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
	(active as HTMLElement | null)?.blur?.();
	document.body.replaceChildren();
	vi.restoreAllMocks();
});
const setup = async (source = true) => {
	const view = await setupFormattingViewer(source);
	const dialog = (name: string) =>
		view.root.querySelector<HTMLElement & { open: boolean }>(`.${name}`)!;
	const dialogButton = (name: string, label: string) =>
		dialog(name)
			.querySelector(`[label="${label}"]`)!
			.shadowRoot!.querySelector<HTMLButtonElement>('button')!
			.click();
	const launcher = (command: string) =>
		view.root.querySelector<HTMLElement>(`office-ui-ribbon-group[launcher="${command}"]`)!;
	const input = <T extends HTMLInputElement | HTMLSelectElement>(name: string) =>
		view.root.querySelector<T>(`[name="${name}"]`)!;
	return { ...view, dialog, dialogButton, launcher, input };
};

it('edits a selected existing field through the reachable Field dialog and history', async () => {
	const view = await setup();
	view.selection();
	view.press('field');
	const category = view.input<HTMLSelectElement>('field-category');
	category.value = 'page';
	category.dispatchEvent(new Event('change'));
	view.dialogButton('field-dialog', 'OK');
	await vi.waitFor(() => expect(view.edits).toHaveLength(1));
	await view.done();
	const original = view.shape().text.plainText;
	view.press('field');
	const target = view.input<HTMLSelectElement>('field-target');
	expect([...target.options].map((option) => option.value)).toEqual(['', '0']);
	target.value = '0';
	target.dispatchEvent(new Event('change'));
	expect(view.input<HTMLInputElement>('field-formula').value).toBe('PAGENAME()');
	view.input<HTMLInputElement>('field-formula').value = 'Width*2';
	view.input<HTMLSelectElement>('field-format').value = '0.00';
	view.dialogButton('field-dialog', 'OK');
	await vi.waitFor(() => expect(view.edits).toHaveLength(2));
	await view.done();
	expect(view.edits[1]![0]).toMatchObject({
		type: 'update-text-field',
		fieldIndex: '0',
		formula: 'Width*2',
		format: '0.00',
	});
	expect(view.shape().text.fields).toHaveLength(1);
	const edited = view.shape().text.plainText;
	expect(edited).not.toBe(original);
	await view.controller.undo();
	expect(view.shape().text.plainText).toBe(original);
	await view.controller.redo();
	expect(view.shape().text.plainText).toBe(edited);
	view.dispose();
});

it('opens the Text dialog from the Font and Paragraph launchers and writes only changes', async () => {
	const view = await setup();
	expect(view.launcher('font-dialog').hasAttribute('launcher-disabled')).toBe(true);
	view.selection();
	expect(view.launcher('font-dialog').hasAttribute('launcher-disabled')).toBe(false);
	view.launcher('paragraph-dialog').dispatchEvent(
		new CustomEvent('office-command', {
			detail: { command: 'paragraph-dialog' },
			bubbles: true,
			composed: true,
		}),
	);
	await vi.waitFor(() => expect(view.dialog('text-dialog')?.open).toBe(true));
	expect(
		view.root.querySelector('[data-text-tab="paragraph"]')!.getAttribute('aria-selected'),
	).toBe('true');
	view.input<HTMLSelectElement>('text-textCase').value = 'all-caps';
	view.input<HTMLInputElement>('text-letterSpacing').value = '1.5';
	view.input<HTMLInputElement>('text-spaceAfter').value = '6';
	view.input<HTMLInputElement>('text-backgroundOn').checked = true;
	view.input<HTMLInputElement>('text-backgroundColor').value = '#ffee00';
	view.dialogButton('text-dialog', 'OK');
	await vi.waitFor(() => expect(view.edits).toHaveLength(1));
	await view.done();
	expect(view.edits[0]![0]).toEqual({
		type: 'format-text',
		pageId: '1',
		shapeId: '1',
		textCase: 'all-caps',
		letterSpacing: 1.5,
		spaceAfter: 6,
		textBackground: '#ffee00',
	});
	expect(view.dialog('text-dialog').open).toBe(false);
	const text = view.shape().text;
	expect(text.runs[0]).toMatchObject({ textCase: 'all-caps' });
	expect(text.backgroundColor).toBe('#ffee00');
	expect(view.feedback.at(-1)).toBe('Updated text formatting.');
	await view.controller.undo();
	expect(view.shape().text.backgroundColor).toBeUndefined();
	view.dispose();
});

it('opens one Text dialog for what is selected when it has loaded', async () => {
	const view = await setup();
	view.selection();
	const open = () =>
		view.launcher('font-dialog').dispatchEvent(
			new CustomEvent('office-command', {
				detail: { command: 'font-dialog' },
				bubbles: true,
				composed: true,
			}),
		);
	open();
	open();
	await vi.waitFor(() => expect(view.dialog('text-dialog')?.open).toBe(true));
	expect(view.root.querySelectorAll('.text-dialog')).toHaveLength(1);
	view.dialogButton('text-dialog', 'Cancel');
	open();
	expect(view.dialog('text-dialog').open).toBe(true);
	view.dispose();
});

it('toggles the Text Block tool with its button and Ctrl+Shift+4', async () => {
	const view = await setup();
	expect(view.button('text-block').disabled).toBe(false);
	view.press('text-block');
	expect(view.button('text-block').getAttribute('pressed')).toBe('true');
	expect(view.viewport.dataset.textBlock).toBe('true');
	expect(view.feedback.at(-1)).toMatch(/Text Block tool/);
	view.viewport.dispatchEvent(
		new KeyboardEvent('keydown', {
			key: '$',
			code: 'Digit4',
			ctrlKey: true,
			shiftKey: true,
			bubbles: true,
			composed: true,
		}),
	);
	expect(view.button('text-block').getAttribute('pressed')).toBe('false');
	view.dispose();
	const readOnly = await setup(false);
	expect(readOnly.button('text-block').disabled).toBe(true);
	readOnly.dispose();
});

it('inserts a symbol into the selected shape text through an undoable range edit', async () => {
	const view = await setup();
	expect(view.button('symbol').disabled).toBe(true);
	view.selection();
	view.press('symbol');
	expect(view.dialog('symbol-dialog').open).toBe(true);
	view.root
		.querySelector('office-ui-symbol-picker')!
		.dispatchEvent(
			new CustomEvent('office-symbol-pick', { detail: { symbol: '©', code: 'U+00A9' } }),
		);
	await vi.waitFor(() => expect(view.edits).toHaveLength(1));
	await view.done();
	expect(view.edits[0]![0]).toMatchObject({ type: 'replace-text-ranges' });
	expect(view.shape().text.plainText).toBe('Formatted shape©');
	view.dispose();
});

it('inserts the symbol at the text editor caret without saving', async () => {
	const view = await setup();
	const details = document.createElement('details');
	details.open = true;
	const editor = document.createElement('textarea');
	editor.id = 'edit-text';
	editor.value = 'abc';
	details.append(editor);
	view.root.append(details);
	view.selection();
	editor.focus();
	editor.setSelectionRange(1, 1);
	view.press('symbol');
	view.root
		.querySelector('office-ui-symbol-picker')!
		.dispatchEvent(
			new CustomEvent('office-symbol-pick', { detail: { symbol: '™', code: 'U+2122' } }),
		);
	await vi.waitFor(() => expect(editor.value).toBe('a™bc'));
	expect(view.edits).toEqual([]);
	view.dispose();
});

it('inserts page and geometry fields that render as evaluated text and stay undoable', async () => {
	const view = await setup();
	expect(view.button('field').disabled).toBe(true);
	view.selection();
	view.press('field');
	expect(view.dialog('field-dialog').open).toBe(true);
	const category = view.input<HTMLSelectElement>('field-category');
	category.value = 'page';
	category.dispatchEvent(new Event('change'));
	expect(view.input<HTMLSelectElement>('field-field').value).toBe('PAGENAME()');
	view.dialogButton('field-dialog', 'OK');
	await vi.waitFor(() => expect(view.edits).toHaveLength(1));
	await view.done();
	expect(view.edits[0]![0]).toMatchObject({ type: 'insert-text-field', formula: 'PAGENAME()' });
	expect(view.shape().text.plainText).toBe('Formatted shapeImported page');
	expect(view.shape().text.fields).toHaveLength(1);
	expect(view.dialog('field-dialog').open).toBe(false);
	view.press('field');
	category.value = 'custom';
	category.dispatchEvent(new Event('change'));
	view.input<HTMLInputElement>('field-formula').value = 'INDIRECT("x")';
	view.dialogButton('field-dialog', 'OK');
	await vi.waitFor(() =>
		expect(view.dialog('field-dialog').querySelector('[role="alert"]')!.textContent).toMatch(
			/dynamic/,
		),
	);
	await view.controller.undo();
	expect(view.shape().text.fields).toBeUndefined();
	view.dispose();
});

it('shows a language it does not offer in the Font tab and the Language dialog, and keeps it', async () => {
	const view = await setup();
	view.selection();
	for (const [language, label] of [
		[3076, 'Chinese (Hong Kong SAR)'],
		[1039, 'Language 1039'],
	] as const) {
		await view.controller.applyEdits([
			{ type: 'format-text', pageId: '1', shapeId: '1', language },
		]);
		view.launcher('font-dialog').dispatchEvent(
			new CustomEvent('office-command', {
				detail: { command: 'font-dialog' },
				bubbles: true,
				composed: true,
			}),
		);
		await vi.waitFor(() => expect(view.dialog('text-dialog')?.open).toBe(true));
		view.press('language');
		for (const name of ['text-language', 'language']) {
			const select = view.input<HTMLSelectElement>(name);
			expect([select.value, select.selectedOptions[0]?.textContent]).toEqual([
				String(language),
				label,
			]);
		}
		const count = view.edits.length;
		view.dialogButton('text-dialog', 'OK');
		view.dialogButton('language-dialog', 'Cancel');
		expect(view.edits).toHaveLength(count);
		expect(view.shape().text.runs[0]!.language).toBe(language);
	}
	view.dispose();
});

it('marks the proofing language, keeps Thesaurus disabled without a service and starts Spelling in the editor', async () => {
	const view = await setup();
	expect(view.button('thesaurus').disabled).toBe(true);
	expect(view.button('thesaurus').title).toMatch(/No thesaurus dictionary/);
	view.selection();
	view.press('language');
	expect(view.dialog('language-dialog').open).toBe(true);
	view.input<HTMLSelectElement>('language').value = '1036';
	view.dialogButton('language-dialog', 'OK');
	await vi.waitFor(() => expect(view.edits).toHaveLength(1));
	await view.done();
	expect(view.edits[0]![0]).toMatchObject({ type: 'format-text', language: 1036 });
	expect(view.shape().text.runs[0]!.language).toBe(1036);
	// Spelling selects the first shape with text and opens it for in-place editing.
	view.controller.clearSelection();
	view.press('spelling');
	expect(view.controller.state.selectedShape?.id).toBe('1');
	expect(view.feedback.at(-1)).toMatch(/browser's spell checker/);
	view.dispose();
});
