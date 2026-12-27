// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { defineOfficeCloudDialog } from './define-cloud-dialog';

afterEach(() => document.body.replaceChildren());

describe('office-ui-cloud-dialog', () => {
	it('is the shared dialog with a mark before its title', async () => {
		await defineOfficeCloudDialog();
		const dialog = document.createElement('office-ui-cloud-dialog');
		dialog.setAttribute('heading', 'Open from OneDrive');
		dialog.setAttribute('open', '');
		document.body.append(dialog);
		const box = dialog.shadowRoot!.querySelector('[role=dialog]')!;
		expect(box.getAttribute('aria-modal')).toBe('true');
		expect(box.querySelector('h2')!.textContent).toBe('Open from OneDrive');
		expect(box.querySelector('header')!.firstElementChild!.getAttribute('class')).toBe('mark');
		box.querySelector<HTMLButtonElement>('.close')!.click();
		expect(dialog.hasAttribute('open')).toBe(false);
	});
});
