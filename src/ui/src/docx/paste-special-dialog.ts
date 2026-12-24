// Home > Paste > Paste Special (Ctrl+Alt+V): choose which of the clipboard's formats to paste.
import type { EditorView } from 'prosemirror-view';
import { readClipboardContents, type ClipboardContents } from '../files/clipboard-read';
import { dialogButton, labelled } from './dialog-fields';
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
import { pastePayload, type PasteOption } from './paste-options';

/** The formats Paste Special offers for what the browser let the editor read. */
export function pasteSpecialFormats(
	contents: ClipboardContents,
): Array<{ option: PasteOption | 'rtf' | 'picture'; label: LocalizationKey }> {
	return [
		...(contents.html ? [{ option: 'source' as const, label: 'HTML Format' as const }] : []),
		...(contents.rtf?.html
			? [{ option: 'rtf' as const, label: 'Formatted Text (RTF)' as const }]
			: []),
		...(contents.text ? [{ option: 'text' as const, label: 'Unformatted Text' as const }] : []),
		...(contents.picture
			? [
					{
						option: 'picture' as const,
						label:
							contents.picture.type === 'image/svg+xml'
								? ('Picture (SVG)' as const)
								: ('Picture (PNG)' as const),
					},
				]
			: []),
	];
}

/** `insertPicture` puts a picture at the selection; without it no picture format is offered. */
export function createPasteSpecialDialog(
	viewOf: () => EditorView | undefined,
	insertPicture?: (file: File) => Promise<boolean>,
): FormatDialog {
	const element = createDialogShell('Paste Special', 'dve-format-dialog dve-paste-special');
	const formats = document.createElement('select');
	formats.size = 4;
	const note = document.createElement('p');
	note.className = 'dve-paste-special-note';
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	let locale: EditorLocale = 'en';
	let contents: ClipboardContents | null = null;
	let currentTarget: (() => EditorView | undefined) | undefined;
	let opening = 0;
	const hide = () => {
		opening++;
		currentTarget = undefined;
		contents = null;
		setDialogOpen(element, false);
		element.replaceChildren();
		viewOf()?.focus();
	};
	const submit = () => {
		const view = currentTarget?.();
		const option = formats.value as PasteOption | 'rtf' | 'picture';
		if (!view || !contents || !formats.value) return hide();
		if (option === 'picture') {
			const { picture } = contents;
			hide();
			if (picture) void insertPicture?.(picture);
			return;
		}
		const payload =
			option === 'rtf' ? contents.rtf : { html: contents.html, text: contents.text ?? '' };
		hide();
		if (payload) pastePayload(view, payload, option === 'rtf' ? 'source' : option);
	};
	const show = (message: LocalizationKey | null) => {
		const content = message
			? [note, dialogActions(ok)]
			: [labelled('Paste as:', formats), dialogActions(cancel, ok)];
		element.replaceChildren(...content);
		localizeDialog(element, locale);
		note.textContent = message ? translate(locale, message) : '';
		setDialogOpen(element, true);
		(message ? ok : formats).focus();
	};
	cancel.addEventListener('click', hide);
	ok.addEventListener('click', () => (contents && formats.value ? submit() : hide()));
	formats.addEventListener('dblclick', submit);
	formats.addEventListener('keydown', (event) => {
		if (event.key !== 'Enter') return;
		event.preventDefault();
		submit();
	});
	onDialogDismiss(element, hide);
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
			const { doc, selection } = view.state;
			currentTarget = () =>
				viewOf() === view &&
				!view.isDestroyed &&
				view.editable &&
				view.state.doc === doc &&
				selection.eq(view.state.selection)
					? view
					: undefined;
			const attempt = ++opening;
			contents = null;
			void readClipboardContents(Boolean(insertPicture))
				.then((read) => (read ? { read } : { denied: true }))
				.catch(() => ({ denied: true }))
				.then((result) => {
					if (attempt !== opening || !currentTarget?.()) return;
					if ('denied' in result) {
						show(
							'The browser did not let the editor read the clipboard. Press Ctrl+V to paste instead.',
						);
						return;
					}
					const offered = pasteSpecialFormats(result.read);
					if (!offered.length) {
						show('The clipboard holds nothing the editor can paste.');
						return;
					}
					contents = result.read;
					formats.replaceChildren(
						...offered.map(({ option, label }) => new Option(translate(locale, label), option)),
					);
					formats.selectedIndex = 0;
					show(null);
				});
		},
	};
}
