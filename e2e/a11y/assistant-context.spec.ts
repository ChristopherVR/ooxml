/**
 * What the assistant is asked about: the part of the open file the user selected, in each editor,
 * and all files of a project. Its reply names places in those files, and each opens there. The
 * on-device preview assistant answers, so these need no model and no network.
 */
import type { Page } from '@playwright/test';
import { axeViolations } from './support/axe';
import {
	excelWorkbook,
	powerPointTextDeck,
	visioDrawing,
	wordDocument,
	type FixtureFile,
} from './support/fixtures';
import { expect, openHome, settle, test, type Product } from './support/suite';

test.use({ viewport: { width: 1440, height: 900 } });
test.setTimeout(120_000);

const FILES: Record<Product, () => FixtureFile | Promise<FixtureFile>> = {
	docx: wordDocument,
	xlsx: excelWorkbook,
	pptx: powerPointTextDeck,
	vsdx: visioDrawing,
};
/** Selects something the way a user does, and says how the assistant should name it. */
const SELECT: Record<Product, (page: Page) => Promise<{ chip: RegExp; reply: RegExp }>> = {
	async docx(page) {
		await page.locator('.ProseMirror').first().getByText('First section').click();
		await page.keyboard.press('Home');
		await page.keyboard.press('Shift+End');
		return { chip: /“First section”/u, reply: /You selected text in 1 paragraph\./u };
	},
	async xlsx(page) {
		await page
			.locator('xlsx-editor')
			.evaluate((editor) => (editor as HTMLElement & { focusGrid(): void }).focusGrid());
		for (const key of ['ArrowDown', 'Shift+ArrowDown', 'Shift+ArrowRight'])
			await page.keyboard.press(key);
		return { chip: /Sales!A2:B3/u, reply: /You selected Sales!A2:B3\./u };
	},
	async pptx(page) {
		await page.locator('[data-pptx-viewport] [data-pptx-element="true"]').first().click();
		return { chip: /Slide 1: 1 object/u, reply: /You are on slide 1\./u };
	},
	async vsdx(page) {
		// From the keyboard: a connector can cross the middle of a shape, where a click would land.
		await page.getByRole('region', { name: 'Diagram canvas' }).focus();
		await page.keyboard.press('Tab');
		await page.keyboard.press('Enter');
		return { chip: /1 shape/u, reply: /You selected 1 shape\./u };
	},
};

/** What axe finds in the suite's own page; each editor has gates of its own. */
const ownViolations = async (page: Page) =>
	(await axeViolations(page)).filter(({ targets }) => targets.some((t) => !t.includes(' >> ')));

async function openWithAssistant(page: Page, kind: Product) {
	await openHome(page);
	await page.locator('#file-input').setInputFiles(await FILES[kind]());
	await page.locator('.document-host:not([hidden])').waitFor();
	// A deck takes over ten seconds to open in WebKit on a busy machine.
	await page.waitForFunction(
		() => /^(Ready|Local|Saved)/u.test(document.getElementById('status')?.textContent ?? ''),
		undefined,
		{ timeout: 60_000 },
	);
	await page.locator('#assistant-toggle').click();
	await expect(page.locator('#ai-scope .chat-chip')).toHaveCount(1);
}

async function ask(page: Page, prefix: 'ai' | 'chat', text: string) {
	await page.locator(`#${prefix}-input`).fill(text);
	await page.locator(`#${prefix}-send`).click();
	const reply = page.locator(`#${prefix}-messages .from-assistant`).last();
	await expect(reply.locator('.chat-msg-actions')).toBeVisible();
	return reply;
}

for (const kind of Object.keys(FILES) as Product[])
	test(`the selection in ${kind} is what the question is about`, async ({ page }) => {
		await openWithAssistant(page, kind);
		await expect(page.locator('#ai-selection')).toBeHidden();
		const { chip, reply } = await SELECT[kind](page);
		const selection = page.locator('#ai-selection .chat-chip');
		await expect(selection).toContainText(chip);
		// Going to the message box must not lose it.
		await page.locator('#ai-input').click();
		await page.keyboard.type('Explain this');
		await expect(selection).toContainText(chip);
		await expect(await ask(page, 'ai', 'Explain this')).toContainText(reply);
		await expect(page.locator('#ai-messages .from-user').last()).toContainText(chip);
		// PowerPoint's ribbon is in the page itself and has its own baseline (axe.spec.ts).
		if (kind !== 'pptx') {
			await settle(page);
			expect(await ownViolations(page)).toEqual([]);
		}

		await selection.getByRole('button').click();
		await expect(page.locator('#ai-selection')).toBeHidden();
		await expect(await ask(page, 'ai', 'And the whole file?')).not.toContainText(reply);
	});

test('a request sent at once is about what is selected then, not a moment before', async ({
	page,
}) => {
	await openWithAssistant(page, 'xlsx');
	await SELECT.xlsx(page);
	await expect(page.locator('#ai-selection .chat-chip')).toContainText('Sales!A2:B3');
	await page.locator('#ai-input').fill('Explain this');
	await page.locator('xlsx-editor').evaluate((editor) => {
		(editor as HTMLElement & { select(ref: string): void }).select('B4');
		document.getElementById('ai-send')?.click();
	});
	await expect(page.locator('#ai-messages .from-user')).toContainText('Sales!B4');
	await expect(page.locator('#ai-messages .from-assistant')).toContainText(
		'You selected Sales!B4.',
	);
});

test('a cited cell opens at its place, and says so when the file has changed since', async ({
	page,
}) => {
	await openWithAssistant(page, 'xlsx');
	const reply = await ask(page, 'ai', 'Describe this');
	const select = (ref: string) =>
		page
			.locator('xlsx-editor')
			.evaluate(
				(editor, at) => (editor as HTMLElement & { select(ref: string): void }).select(at),
				ref,
			);
	const selected = () =>
		page
			.locator('xlsx-editor')
			.evaluate((editor) => (editor as HTMLElement & { getSelection(): string }).getSelection());
	await select('D9');
	await reply.getByRole('button', { name: 'Sales', exact: true }).click();
	await expect.poll(selected).toBe('A1');
	await expect(page.locator('#status')).not.toContainText('changed after');

	await select('D9');
	await page
		.locator('xlsx-editor')
		.evaluate((editor) => (editor as HTMLElement & { focusGrid(): void }).focusGrid());
	await page.keyboard.type('5');
	await page.keyboard.press('Enter');
	await reply.getByRole('button', { name: 'Sales', exact: true }).click();
	await expect.poll(selected).toBe('A1');
	await expect(page.locator('#status')).toContainText('changed after the reply was written');
});

test('a question about a project reads all its files and opens the places it cites', async ({
	page,
}) => {
	await openHome(page);
	for (const kind of ['docx', 'xlsx'] as const) {
		await page.locator('#file-input').setInputFiles(await FILES[kind]());
		await page.locator('.document-host:not([hidden])').waitFor();
		await page.locator('#tabs [data-home]').click();
	}
	await page.locator('#rail [data-library=project]').click();
	const dialog = page.getByRole('dialog', { name: 'New project' });
	await dialog.getByLabel('Project name').fill('Annual review');
	for (const box of await dialog.getByRole('checkbox').all()) await box.check();
	await dialog.getByRole('button', { name: 'Create project' }).click();
	await page.getByRole('button', { name: 'Ask about this project' }).click();
	await expect(page.locator('#chat-scope .chat-chip')).toHaveText(/Annual review \(2 files\)/u);
	const reply = await ask(page, 'chat', 'Summarize the review');
	await expect(reply).toContainText('Accessible report.docx');
	await expect(reply).toContainText('Accessible sales.xlsx');
	await expect(page.locator('#chat-messages .from-user')).toContainText('Annual review');
	await settle(page);
	expect(await ownViolations(page)).toEqual([]);

	// The project stays a choice of its own in the picker and can be removed.
	await page.locator('#chat-context').click();
	await page.getByRole('menuitem', { name: 'Choose files and open tabs...' }).click();
	await expect(page.getByLabel('Annual review (all its files)')).toBeChecked();
	await page.keyboard.press('Escape');

	await reply.getByRole('button', { name: 'Sales', exact: true }).click();
	await page.waitForURL(/#\/file\//u);
	await expect(page.locator('xlsx-editor')).toBeVisible();
});

test('a workspace without attachments offers no question about a project', async ({ page }) => {
	await page.route('**/ai-config.json', (route) =>
		route.fulfill({ json: { features: { attachFiles: false } } }),
	);
	await openHome(page);
	await page.locator('#rail [data-library=project]').click();
	const dialog = page.getByRole('dialog', { name: 'New project' });
	await dialog.getByLabel('Project name').fill('Annual review');
	await dialog.getByRole('button', { name: 'Create project' }).click();
	await expect(page.getByRole('button', { name: 'Manage project' })).toBeVisible();
	await expect(page.locator('#project-ask')).toBeHidden();
});
