import { afterEach, describe, expect, it } from 'vitest';

import { alertDialog, confirmDialog } from './controls';
import { displayLanguageFor, setDisplayLanguage } from './language-scope';

const dialog = () => document.querySelector<HTMLElement>('office-ui-message-dialog')!;
const viewer = (language: string) => {
	const root = document.createElement('div');
	root.dataset.officeLanguage = language;
	root.append(document.createElement('button'));
	document.body.append(root);
	return root;
};

afterEach(() => {
	document.body.replaceChildren();
});

describe('the display language of an overlay outside its editor', () => {
	it('is the one around the host, through shadow roots', () => {
		const root = viewer('ja');
		const control = document.createElement('div');
		root.append(control);
		const inner = document.createElement('span');
		control.attachShadow({ mode: 'open' }).append(inner);
		viewer('ko');
		expect(displayLanguageFor(inner, document)).toBe('ja');
	});

	it('reads the locale attribute of an editor element too', () => {
		const editor = document.createElement('div');
		editor.setAttribute('locale', 'ko');
		document.body.append(editor);
		expect(displayLanguageFor(editor, document)).toBe('ko');
	});

	it('falls back to the focused editor, then to the only language on the page', () => {
		const japanese = viewer('ja');
		expect(displayLanguageFor(null, document)).toBe('ja');
		viewer('ko');
		expect(displayLanguageFor(null, document)).toBeUndefined();
		japanese.querySelector('button')!.focus();
		expect(displayLanguageFor(null, document)).toBe('ja');
	});

	it('leaves an overlay alone when no editor names a language', () => {
		const overlay = document.createElement('div');
		setDisplayLanguage(displayLanguageFor(null, document), overlay);
		expect(overlay.hasAttribute('data-office-language')).toBe(false);
	});

	it('marks a message dialog that lands on the page', async () => {
		const root = viewer('ja');
		const asked = confirmDialog({ title: '確認', message: '?', host: root });
		expect(dialog().parentElement).toBe(document.body);
		expect(dialog().dataset.officeLanguage).toBe('ja');
		dialog().shadowRoot!.querySelector<HTMLButtonElement>('button.cancel')!.click();
		await asked;
		// Without a host it is still the viewer the reader works in.
		const told = alertDialog({ title: '通知', message: '!' });
		expect(dialog().dataset.officeLanguage).toBe('ja');
		dialog().shadowRoot!.querySelector<HTMLButtonElement>('button.confirm')!.click();
		await told;
	});
});
