import type { Page } from '@playwright/test';
import { expect, openHome, settle, test } from './support/suite';
import { axeViolations } from './support/axe';

test.use({ serviceWorkers: 'block', layout: 'simple' });

async function askAboutDeck(page: Page, all = false) {
	await openHome(page);
	for (const id of ['project-brief', 'project-update']) {
		await page.locator('#create-new').click();
		await page.locator(`#dialog [data-template-id="${id}"]`).click();
		await page.waitForURL(/#\/file\//u);
		await page.locator('#tabs [data-home]').click();
	}
	if (all) await page.locator('#select-files').check();
	else await page.getByRole('checkbox', { name: 'Select Project update.pptx' }).check();
	await page.locator('#ask-selected').click();
	await page.locator('#chat-input').fill('Which files did I attach?');
	await page.locator('#chat-send').click();
	const answer = page.locator('#chat-messages .from-assistant');
	await expect(answer.locator('.chat-references')).toBeVisible({ timeout: 30000 });
	return answer;
}

test('a phrase selected in a reply searches only its local attachment and opens the matching slide', async ({
	page,
	context,
}) => {
	const answer = await askAboutDeck(page);
	// Observe the lookup in a restored chat without open editors doing background font work.
	await page.reload();
	await expect(answer.locator('.chat-references')).toBeVisible();
	await expect(page.locator('#tabs .file-tab')).toHaveCount(0);
	const origin = new URL(page.url()).origin;
	const unexpected: string[] = [];
	context.on('request', (r) => {
		const url = new URL(r.url());
		if (url.origin !== origin || url.search || r.method() !== 'GET') unexpected.push(r.url());
	});
	const find = answer.getByRole('button', { name: 'Find in attachments' });
	await answer
		.locator('.md')
		.getByText('Workshop supplies', { exact: true })
		.evaluate((text) => {
			window.getSelection()?.selectAllChildren(text);
		});
	await find.click();
	const dialog = page.getByRole('dialog', { name: 'Find in attachments' });
	const term = dialog.getByRole('searchbox', { name: 'Find a phrase' });
	await expect(term).toHaveValue('Workshop supplies');
	await expect(dialog.locator('mark')).toHaveText('Workshop supplies', { timeout: 25000 });
	await term.fill('household item');
	await term.press('Enter');
	await expect(dialog.getByRole('status')).toContainText('No matching text found');
	await term.fill('Workshop');
	await term.press('Enter');
	await expect(dialog.locator('mark')).toHaveCount(2);
	await expect(dialog.locator('h3 button > span:last-child')).toHaveText(['Project update.pptx']);
	await expect(dialog.getByRole('status')).toHaveText('1 saved file checked.');
	await page.setViewportSize({ width: 360, height: 780 });
	await settle(page);
	expect(await dialog.evaluate((d) => d.scrollWidth <= d.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	expect(unexpected).toEqual([]);
	// Opening the editor follows the user's regular font and connected file settings.
	await dialog.getByRole('button', { name: /Slide 3.*Workshop supplies/u }).press('Enter');
	await expect(page.locator('#doc-position')).toHaveText('Slide 3 / 4');
	await expect(page.getByRole('tab', { name: 'Chat' })).toBeVisible();
	await page.locator('#tab-chat').click();
	await expect(answer).toBeVisible();
	await expect(page.locator('#chat-messages .from-user')).toHaveCount(1);
});

test('a later saved revision stays out of an earlier reply even after reopening Chat', async ({
	page,
}) => {
	const answer = await askAboutDeck(page, true);
	await page.locator('#tabs [data-home]').click();
	await page.getByRole('button', { name: 'File actions: Project update.pptx' }).click();
	await page.getByRole('menuitem', { name: /^Rename/u }).click();
	const name = page.getByRole('textbox', { name: 'File name' });
	await name.fill('Later deck.pptx');
	await name.press('Enter');
	await expect(page.locator('#files')).toContainText('Later deck.pptx');
	await page.locator('#tab-chat').click();
	const find = answer.getByRole('button', { name: 'Find in attachments' });
	await find.press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Find in attachments' });
	const input = dialog.getByRole('searchbox');
	await expect(input).toBeFocused();
	await input.fill('Workshop');
	await input.press('Enter');
	await expect(dialog.getByRole('status')).toContainText('Skipped Project update.pptx');
	await expect(dialog.locator('h3 button > span:last-child')).toHaveText(['Project brief.docx'], {
		timeout: 25000,
	});
	await expect(dialog.locator('.attachment-results')).not.toContainText('Later deck');
	await input.fill('not in the available copy');
	await input.press('Enter');
	await expect(dialog.getByRole('status')).toContainText('No matches in the text checked');
	await expect(dialog.getByRole('status')).toContainText('Skipped Project update.pptx');
	await input.fill('unfinished');
	await input.press('Enter');
	await page.keyboard.press('Escape');
	await expect(find).toBeFocused();
	await find.press('Enter');
	await expect(input).toHaveValue('');
	await expect(dialog.locator('.attachment-results')).toBeEmpty();
});

test('a blocked search worker cannot report a negative match in chat or Home', async ({
	page,
	context,
}) => {
	const answer = await askAboutDeck(page);
	await context.route(/\/suite-assets\/content-search-worker-[\w-]+\.js$/u, (route) =>
		route.abort(),
	);
	await answer.getByRole('button', { name: 'Find in attachments' }).click();
	const dialog = page.getByRole('dialog', { name: 'Find in attachments' });
	await dialog.getByRole('searchbox').fill('Workshop');
	await dialog.getByRole('searchbox').press('Enter');
	await expect(dialog.getByRole('status')).toContainText('Saved text could not be checked');
	await expect(dialog.getByRole('status')).toContainText('1 skipped');
	await page.keyboard.press('Escape');
	await page.locator('#tabs [data-home]').click();
	await page.locator('#search').fill('Workshop');
	await page.locator('#search-content').check();
	await expect(page.locator('#content-progress')).toContainText('2 skipped');
	await expect(page.locator('#empty-title')).toHaveText('Saved text could not be checked');
});
