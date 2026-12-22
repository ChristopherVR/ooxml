// Restrict Editing > Formatting restrictions > Settings: the styles "Limit formatting to a selection
// of styles" allows (the others get `w:locked`), and whether the document's theme can be changed.
import {
	styleCatalogsOf,
	styleLockChoices,
	withStyleLocks,
	type DocumentModel,
} from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { checkbox, dialogButton, fieldset, row } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import { focusView } from './focus-view';
import type { FormatDialog } from './font-dialog';
import type { EditorLocale } from './localization';

export interface FormattingRestrictionsHost {
	/** The body, whose document holds the style definitions. */
	view(): EditorView | undefined;
	model(): DocumentModel;
	canEdit(): boolean;
	/** Stores what the editing surface does not hold. */
	store(changes: Pick<DocumentModel, 'latentStyles' | 'styleLockTheme' | 'styleLockQFSet'>): void;
}

export function createFormattingRestrictionsDialog(host: FormattingRestrictionsHost): FormatDialog {
	const element = createDialogShell('Formatting restrictions', 'dve-format-dialog');
	const list = document.createElement('div');
	list.style.cssText = 'display:flex;flex-direction:column;max-height:40vh;overflow:auto';
	const theme = checkbox('Block theme or scheme switching');
	const styleSet = checkbox('Block Quick Style Set switching');
	const all = dialogButton('All');
	const none = dialogButton('None');
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	const content = [
		fieldset('Checked styles are allowed', list, row(all, none)),
		theme.wrapper,
		styleSet.wrapper,
		dialogActions(cancel, ok),
	];
	let boxes: [id: string, input: HTMLInputElement][] = [];
	let locale: EditorLocale = 'en';
	let returnTo: HTMLElement | undefined;
	const hide = () => {
		setDialogOpen(element, false);
		element.replaceChildren();
		if (returnTo?.isConnected) returnTo.focus();
		else focusView(host.view());
	};
	const check = (on: boolean) => {
		for (const [, input] of boxes) input.checked = on;
	};
	all.addEventListener('click', () => check(true));
	none.addEventListener('click', () => check(false));
	cancel.addEventListener('click', hide);
	ok.addEventListener('click', () => {
		const view = host.view();
		if (!view || !host.canEdit()) return;
		const model = host.model();
		const next = withStyleLocks(model, new Map(boxes.map(([id, input]) => [id, !input.checked])));
		if (
			next.paragraphStyles !== model.paragraphStyles ||
			next.characterStyles !== model.characterStyles
		)
			view.dispatch(view.state.tr.setDocAttribute('styleCatalogs', styleCatalogsOf(next)));
		if (
			next.latentStyles !== model.latentStyles ||
			theme.input.checked !== Boolean(model.styleLockTheme) ||
			styleSet.input.checked !== Boolean(model.styleLockQFSet)
		)
			host.store({
				...(next.latentStyles && { latentStyles: next.latentStyles }),
				styleLockTheme: theme.input.checked,
				styleLockQFSet: styleSet.input.checked,
			});
		hide();
	});
	onDialogDismiss(element, hide);
	return {
		element,
		close: hide,
		get isOpen() {
			return isDialogOpen(element);
		},
		setLocale(next) {
			locale = next;
		},
		open(opener) {
			returnTo = opener;
			const model = host.model();
			element.replaceChildren(...content);
			list.replaceChildren();
			theme.input.checked = Boolean(model.styleLockTheme);
			styleSet.input.checked = Boolean(model.styleLockQFSet);
			ok.disabled = !host.canEdit();
			localizeDialog(element, locale);
			// The names are the document's: they are not translated.
			boxes = styleLockChoices(model).map(({ id, name, locked }) => {
				const box = checkbox(name);
				box.input.checked = !locked;
				list.append(box.wrapper);
				return [id, box.input];
			});
			setDialogOpen(element, true);
			(boxes[0]?.[1] ?? cancel).focus();
		},
	};
}
