// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import {
	ACCESSIBILITY_DEFAULTS,
	applyAccessibilityOptions,
} from '../chrome/accessibility-preferences';
import { writeOfficeProfile } from '../chrome/account-profile';
import { defineXlsxEditor, type XlsxEditorElement } from './component';

defineXlsxEditor();
beforeEach(() => vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] }));
afterEach(() => {
	document.body.replaceChildren();
	applyAccessibilityOptions({ ...ACCESSIBILITY_DEFAULTS }, Object.keys(ACCESSIBILITY_DEFAULTS));
	localStorage.clear();
	vi.useRealTimers();
});

function mount() {
	const editor = document.createElement('xlsx-editor') as XlsxEditorElement;
	editor.workbook = createWorkbook();
	document.body.append(editor);
	return editor;
}
const status = (editor: XlsxEditorElement) =>
	editor
		.shadowRoot!.querySelector('office-ui-status-bar')!
		.shadowRoot!.querySelector<HTMLButtonElement>('[data-item="accessibility"]');

describe('Accessibility options in Excel', () => {
	it('shows the result in the status bar, which opens the pane', async () => {
		const editor = mount();
		await vi.advanceTimersByTimeAsync(5000);
		expect(status(editor)).toBeNull();
		applyAccessibilityOptions({ checkWhileWorking: true }, ['checkWhileWorking']);
		await vi.advanceTimersByTimeAsync(5000);
		expect(status(editor)?.textContent?.trim()).toBe('Accessibility: Good to go');
		status(editor)!.click();
		await vi.waitFor(() =>
			expect(editor.shadowRoot!.querySelector('.xve-a11y-pane:not([hidden])')).not.toBeNull(),
		);
		editor.remove();
		expect(status(editor)).toBeNull();
	});

	it('uses the name of the Office profile until the host sets one', () => {
		writeOfficeProfile({ displayName: 'Ada Lovelace', avatarColor: '#16a34a' });
		const editor = mount();
		expect(editor.authorName).toBe('Ada Lovelace');
		writeOfficeProfile({ displayName: 'Grace Hopper', avatarColor: '#16a34a' });
		expect(editor.authorName).toBe('Grace Hopper');
		editor.setAttribute('author-name', 'Host');
		writeOfficeProfile({ displayName: 'Ada Lovelace', avatarColor: '#16a34a' });
		expect(editor.authorName).toBe('Host');
		editor.authorName = '';
		expect(editor.authorName).toBe('Ada Lovelace');
		expect(editor.hasAttribute('author-name')).toBe(false);
	});
});
