import { translateCollabText } from 'ooxml-core/i18n';
// Through the shared controls: loaded with co-authoring from its own file, the bar would be split out
// of their bundle.
import { defineMessageBar } from '../controls-chrome';
import type { OfficeUiMessageBar } from '../notices/message-bar';
import type { EditorCore } from './editor-core';
import { emit } from './events';
import { translate } from './localization';

/** Time for a screen reader to notice the empty live region before its text arrives. */
const ANNOUNCE_MS = 50;

const show = (bar: OfficeUiMessageBar, locale: EditorCore['locale']) =>
	(bar.state = {
		kind: 'info',
		title: '',
		message: bar.dataset.message ?? '',
		closeLabel: translate(locale, 'Close'),
	});

/**
 * Says that something a person expects is not in a shared document or its file, such as what a
 * co-author sent: `document-warning`, and unless the host cancels that event because it shows the
 * message itself, a bar under the ribbon that stays until the user closes it. `texts` are keys of
 * `collabStrings`, one about certain drawings with the `names` of them.
 */
export function reportLeftOut(core: EditorCore, texts: readonly string[], names = ''): void {
	const { element, locale, shell } = core;
	const messages = texts.map((text) =>
		translateCollabText(text, locale).replace('{names}', () => names),
	);
	const message = messages.join(' ');
	if (!emit(element, 'document-warning', message, { cancelable: true })) return;
	const frame = element.shadowRoot?.querySelector('.dve-frame');
	if (!frame) return;
	const bar = frame.querySelector<OfficeUiMessageBar>('.dve-left-out');
	if (bar) {
		// The message that is still there was perhaps not read yet.
		const shown = bar.dataset.message ?? '';
		const more = messages.filter((text) => !shown.includes(text));
		bar.dataset.message = [shown, ...more].join(' ');
		show(bar, locale);
		return;
	}
	defineMessageBar();
	const added = element.ownerDocument.createElement('office-ui-message-bar') as OfficeUiMessageBar;
	added.className = 'dve-left-out';
	added.dataset.message = message;
	added.addEventListener('office-message-bar-request', () => {
		added.remove();
		core.targetView()?.focus();
	});
	const above = shell.chrome?.signatures.notice ?? shell.toolbar;
	if (above) above.after(added);
	else frame.prepend(added);
	setTimeout(() => show(added, locale), ANNOUNCE_MS);
}

/** Takes the bar away with the document it was about. */
export function clearLeftOut(element: HTMLElement): void {
	element.shadowRoot?.querySelector('.dve-left-out')?.remove();
}
