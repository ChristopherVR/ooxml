import type { EditorView } from 'prosemirror-view';
import { checkbox, dialogButton, labelled, numberInput } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { EditorCore } from './editor-core';

/** `decorative` is the drawing's mark, or undefined where its markup has no place for one. */
export function altTextDialog(
	core: EditorCore,
	view: EditorView,
	pos: number,
	value: string,
	decorative: boolean | undefined,
	apply: (value: string, decorative: boolean) => void,
) {
	const mark = checkbox('Mark as decorative');
	mark.input.checked = Boolean(decorative);
	arrangementDialog(
		core,
		view,
		pos,
		'alt',
		value,
		(text) => apply(text, mark.input.checked),
		(input) => {
			if (decorative === undefined) return [];
			const sync = () => (input.disabled = mark.input.checked);
			mark.input.addEventListener('change', sync);
			sync();
			return [mark.wrapper];
		},
	);
}

export function arrangementDialog(
	core: EditorCore,
	view: EditorView,
	pos: number,
	kind: 'alt' | 'rotate',
	value: string,
	apply: (value: string) => void,
	more: (input: HTMLInputElement | HTMLTextAreaElement) => readonly HTMLElement[] = () => [],
) {
	const root = core.element.shadowRoot;
	if (!root || root.querySelector('.dve-arrange-dialog')) return;
	const dialog = createDialogShell(
		kind === 'alt' ? 'Alt Text' : 'More Rotation Options',
		'dve-format-dialog dve-arrange-dialog',
	);
	const input = kind === 'alt' ? document.createElement('textarea') : numberInput(-360, 360, 1);
	if (input instanceof HTMLTextAreaElement) {
		input.rows = 5;
		input.maxLength = 4000;
	} else {
		input.required = true;
		input.step = 'any';
	}
	input.value = value;
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	const model = view.state.doc;
	const close = () => {
		setDialogOpen(dialog, false);
		dialog.remove();
	};
	cancel.addEventListener('click', close);
	onDialogDismiss(dialog, close);
	ok.addEventListener('click', () => {
		if (!input.reportValidity()) return;
		if (
			!view.isDestroyed &&
			view.editable &&
			core.targetView() === view &&
			view.state.doc === model &&
			view.state.selection.from === pos
		)
			apply(input.value);
		close();
	});
	dialog.append(
		labelled(kind === 'alt' ? 'Description' : 'Rotation (degrees)', input),
		...more(input),
		dialogActions(cancel, ok),
	);
	root.append(dialog);
	localizeDialog(dialog, core.locale);
	setDialogOpen(dialog, true);
	(input.disabled ? ok : input).focus();
}
