import { defineTeamsFileActions, type TeamsFileActions } from './file-actions';
import type { FileEntry, TeamsClient } from 'ooxml-core/teams';

beforeAll(() => defineTeamsFileActions());
afterEach(() => document.body.replaceChildren());

it('keeps transfer actions focusable and prevents repeat requests while one is pending', async () => {
	const actions = document.createElement('teams-file-actions') as TeamsFileActions;
	actions.file = { name: 'brief.docx', url: 'https://suite.test/brief.docx' } as FileEntry;
	let rejectLookup!: (error: Error) => void;
	const lookup = new Promise<string>((_resolve, reject) => {
		rejectLookup = reject;
	});
	const fileUrl = vi.fn(() => lookup);
	actions.client = { fileUrl } as unknown as TeamsClient;
	document.body.append(actions);
	await actions.updateComplete;
	const buttons = [...actions.shadowRoot!.querySelectorAll('button')];
	const download = buttons.find((button) => button.textContent?.trim() === 'Download')!;
	const copy = buttons.find((button) => button.textContent?.trim() === 'Copy link')!;
	copy.click();
	await actions.updateComplete;
	for (const button of [download, copy]) {
		expect(button.disabled).toBe(false);
		expect(button.getAttribute('aria-disabled')).toBe('true');
		button.click();
	}
	expect(fileUrl).toHaveBeenCalledOnce();
	rejectLookup(new Error('File unavailable'));
	await expect
		.poll(() => actions.shadowRoot!.querySelector('[role="alert"]')?.textContent)
		.toBe('File unavailable');
	for (const button of [download, copy]) {
		expect(button.getAttribute('aria-disabled')).toBe('false');
	}
});
