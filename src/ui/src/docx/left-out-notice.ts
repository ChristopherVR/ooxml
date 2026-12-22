import { translateCollabText } from 'ooxml-core/i18n';
import { defineMessageBar, type OfficeUiMessageBar } from '../notices/message-bar';
import type { EditorCore } from './editor-core';
import { emit } from './events';
import { translate } from './localization';

/** Time for a screen reader to notice the empty live region before its text arrives. */
const ANNOUNCE_MS = 50;

/**
 * Says that something a co-author sent is not in the document or its file: `document-warning`, and
 * unless the host cancels that event because it shows the message itself, a bar under the ribbon
 * that stays until the user closes it. `text` is a key of `collabStrings`.
 */
export function reportLeftOut(core: EditorCore, text: string): void {
	const { element, locale, shell } = core;
	const message = translateCollabText(text, locale);
	if (!emit(element, 'document-warning', message, { cancelable: true })) return;
	const frame = element.shadowRoot?.querySelector('.dve-frame');
	if (!frame) return;
	const state = {
		kind: 'info' as const,
		title: '',
		message,
		closeLabel: translate(locale, 'Close'),
	};
	const bar = frame.querySelector<OfficeUiMessageBar>('.dve-left-out');
	if (bar) {
		bar.state = state;
		return;
	}
	defineMessageBar();
	const added = element.ownerDocument.createElement('office-ui-message-bar') as OfficeUiMessageBar;
	added.className = 'dve-left-out';
	added.state = { ...state, message: '' };
	added.addEventListener('office-message-bar-request', () => added.remove());
	const above = shell.chrome?.signatures.notice ?? shell.toolbar;
	if (above) above.after(added);
	else frame.prepend(added);
	setTimeout(() => {
		if (!added.state.message) added.state = state;
	}, ANNOUNCE_MS);
}

/** Takes the bar away with the document it was about. */
export function clearLeftOut(element: HTMLElement): void {
	element.shadowRoot?.querySelector('.dve-left-out')?.remove();
}
