// Table > Delete Cells and Insert Cells: Word's choice of shifting cells or taking whole rows or
// columns. Shifting cells sideways leaves rows of different lengths (gridBefore/gridAfter), which
// the table model cannot hold yet, so those choices stay disabled with the reason.
import type { EditorView } from 'prosemirror-view';
import { dialogButton, fieldset } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { FormatDialog } from './font-dialog';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import { canExecuteTableCommand, executeTableCommand, type TableCommand } from './table-commands';

type Choice = readonly [label: LocalizationKey, command: TableCommand | undefined];

const CHOICES: Record<'delete' | 'insert', readonly Choice[]> = {
	delete: [
		['Shift cells left', undefined],
		['Shift cells up', 'deleteCellsUp'],
		['Delete entire row', 'deleteRow'],
		['Delete entire column', 'deleteColumn'],
	],
	insert: [
		['Shift cells right', undefined],
		['Shift cells down', 'insertCellsDown'],
		['Insert entire row', 'rowBefore'],
		['Insert entire column', 'columnBefore'],
	],
};

/** The Delete Cells or Insert Cells dialog for the cells around the selection. */
export function createCellsDialog(
	kind: 'delete' | 'insert',
	viewOf: () => EditorView | undefined,
): FormatDialog {
	const title = kind === 'delete' ? 'Delete cells' : 'Insert cells';
	const element = createDialogShell(title, 'dve-format-dialog');
	const radios = CHOICES[kind].map(([label, command]) => {
		const wrapper = document.createElement('label');
		wrapper.className = 'dve-dialog-check';
		const input = document.createElement('input');
		input.type = 'radio';
		input.name = `dve-${kind}-cells`;
		input.setAttribute('aria-label', label);
		const text = document.createElement('span');
		text.textContent = label;
		wrapper.append(input, text);
		return { wrapper, input, command };
	});
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	const content = [
		fieldset(title, ...radios.map(({ wrapper }) => wrapper)),
		dialogActions(cancel, ok),
	];
	let locale: EditorLocale = 'en';
	const chosen = () => radios.find(({ input }) => input.checked && !input.disabled)?.command;
	const hide = () => {
		setDialogOpen(element, false);
		element.replaceChildren();
		viewOf()?.focus();
	};
	const submit = () => {
		const view = viewOf();
		const command = chosen();
		if (view && command && executeTableCommand(view, command)) hide();
	};
	cancel.addEventListener('click', hide);
	ok.addEventListener('click', submit);
	onDialogDismiss(element, hide);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' && event.target instanceof HTMLInputElement) {
			event.preventDefault();
			submit();
		}
	});
	return {
		element,
		close: hide,
		setLocale(next) {
			locale = next;
		},
		get isOpen() {
			return isDialogOpen(element);
		},
		open() {
			const view = viewOf();
			if (!view?.editable) return;
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			for (const { input, command } of radios) {
				input.checked = false;
				input.disabled = !command || !canExecuteTableCommand(view, command);
				if (!command) {
					input.title = translate(locale, 'tableTab.shiftSideways');
					input.setAttribute('aria-description', input.title);
				}
			}
			const first = radios.find(({ input }) => !input.disabled);
			if (first) first.input.checked = true;
			ok.disabled = !first;
			setDialogOpen(element, true);
			(first?.input ?? cancel).focus();
		},
	};
}
