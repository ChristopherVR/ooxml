// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	ACCESSIBILITY_DEFAULTS,
	applyAccessibilityOptions,
} from '../chrome/accessibility-preferences';
import { writeOfficeProfile } from '../chrome/account-profile';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => {
	document.body.replaceChildren();
	applyAccessibilityOptions({ ...ACCESSIBILITY_DEFAULTS }, Object.keys(ACCESSIBILITY_DEFAULTS));
	localStorage.clear();
});

function mount() {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	return editor;
}
const status = (editor: DocxEditorElement) =>
	editor
		.shadowRoot!.querySelector('office-ui-status-bar')!
		.shadowRoot!.querySelector<HTMLButtonElement>('[data-item="accessibility"]');

describe('Accessibility options in Word', () => {
	it('checks while the user works and opens the pane from the status bar', async () => {
		const editor = mount();
		expect(status(editor)).toBeNull();
		applyAccessibilityOptions({ checkWhileWorking: true }, ['checkWhileWorking']);
		await vi.waitFor(() => expect(status(editor)?.textContent).toContain('Accessibility: '), 8000);
		status(editor)!.click();
		await vi.waitFor(() =>
			expect(
				editor.shadowRoot!.querySelector('.dve-accessibility-pane:not([hidden])'),
			).not.toBeNull(),
		);
	});

	it('uses the name of the Office profile until the host sets one', () => {
		writeOfficeProfile({ displayName: 'Ada Lovelace', avatarColor: '#16a34a' });
		const editor = mount();
		expect(editor.reviewAuthor).toBe('Ada Lovelace');
		editor.setAttribute('review-author', 'Host');
		writeOfficeProfile({ displayName: 'Grace Hopper', avatarColor: '#16a34a' });
		expect(editor.reviewAuthor).toBe('Host');
		editor.reviewAuthor = '';
		expect(editor.reviewAuthor).toBe('Grace Hopper');
		expect(editor.hasAttribute('review-author')).toBe(false);
	});
});
