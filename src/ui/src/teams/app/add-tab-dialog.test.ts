// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { defineTeamsAddTabDialog, type TeamsAddTabDialog } from './add-tab-dialog';

afterEach(() => document.body.replaceChildren());

async function mount() {
	defineTeamsAddTabDialog();
	const element = document.createElement('teams-add-tab-dialog') as TeamsAddTabDialog;
	document.body.append(element);
	await element.updateComplete;
	const dialog = element.renderRoot.querySelector('dialog')!;
	// jsdom has no modal dialogs, and the late `close` event is what this is about.
	dialog.showModal = () => dialog.setAttribute('open', '');
	dialog.close = () => dialog.removeAttribute('open');
	const closed = vi.fn();
	element.addEventListener('teams-add-tab-close', closed);
	const show = async (open: boolean) => {
		element.open = open;
		await element.updateComplete;
	};
	return { dialog, closed, show };
}

it('stays open when the close event of the last time arrives after it was reopened', async () => {
	const { dialog, closed, show } = await mount();
	await show(true);
	dialog.dispatchEvent(new Event('cancel'));
	expect(closed).toHaveBeenCalledTimes(1);
	await show(false);
	await show(true);
	dialog.dispatchEvent(new Event('close'));
	expect(closed).toHaveBeenCalledTimes(1);
	expect(dialog.open).toBe(true);
});

it('reports a close the browser made by itself', async () => {
	const { dialog, closed, show } = await mount();
	await show(true);
	dialog.close();
	dialog.dispatchEvent(new Event('close'));
	expect(closed).toHaveBeenCalledTimes(1);
});
