import { expect, test, type Page } from '@playwright/test';
import { createEditSession, createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import {
	FRAMEWORKS,
	clickRibbonControl,
	editor,
	goToCell,
	grid,
	nameBoxValue,
	openLanding,
	pageErrors,
	ribbon,
} from './helpers';

/** Notes on B2 and E9, a merge at D2:E2, and the default sheet name. */
async function workbookWithNotes(): Promise<Buffer> {
	const book = createWorkbook();
	const session = createEditSession(book);
	session.setComment(0, { row: 1, col: 1 }, 'Source: ledger export.', 'Ben');
	session.setComment(0, { row: 8, col: 4 }, 'Confirm the balance.', 'Ana');
	session.merge(0, { start: { row: 1, col: 3 }, end: { row: 1, col: 4 } }, 'merge');
	return Buffer.from(await saveXlsx(book));
}

async function open(page: Page, framework: string) {
	await openLanding(page, framework);
	await page.locator('#landing-file').setInputFiles({
		name: 'notes.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await workbookWithNotes(),
	});
	await expect(grid(page)).toBeVisible();
	await ribbon(page).getByRole('tab', { name: 'Review', exact: true }).click();
}

async function notesMenu(page: Page) {
	await clickRibbonControl(
		page,
		ribbon(page).locator('.ribbon-group[data-label="Notes"] button.ribbon-menu-button'),
	);
}
const item = (page: Page, name: string) =>
	editor(page)
		.locator('[role="menuitem"], [role="menuitemcheckbox"]')
		.filter({ hasText: new RegExp(`^\\s*${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*$`) });

for (const framework of FRAMEWORKS)
	test(`${framework}: Notes menu edits, deletes and converts notes, and Convert undoes`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await open(page, framework);
		await goToCell(page, 'B2');
		await notesMenu(page);
		for (const name of [
			'New Note',
			'Edit Note',
			'Delete Note',
			'Previous Note',
			'Next Note',
			'Show/Hide Note',
			'Show All Notes',
			'Convert to Comments',
		])
			await expect(item(page, name)).toBeVisible();
		await item(page, 'Edit Note').click();
		await expect(editor(page).locator('[data-dialog="note"]')).toBeVisible();
		await page.keyboard.press('Escape');
		await expect(editor(page).locator('[data-dialog="note"]')).toHaveCount(0);

		// Delete the note on B2: Edit Note is then unavailable there.
		await notesMenu(page);
		await item(page, 'Delete Note').click();
		await notesMenu(page);
		await expect(item(page, 'Edit Note')).toBeDisabled();
		await page.keyboard.press('Escape');

		// Convert the remaining note (E9) to a threaded comment, then undo it.
		await notesMenu(page);
		await item(page, 'Convert to Comments').click();
		await editor(page)
			.locator('[data-dialog="confirm"]')
			.getByRole('button', { name: 'Convert' })
			.click();
		await ribbon(page).getByRole('button', { name: 'Show Comments', exact: true }).click();
		const pane = editor(page).locator('.xve-comments-pane office-ui-comments-pane');
		await expect(pane.locator('.thread')).toHaveCount(1);
		await goToCell(page, 'A1');
		await page.keyboard.press('Control+Z');
		await expect(pane.locator('.thread')).toHaveCount(0);
		expect(errors).toEqual([]);
	});

for (const framework of FRAMEWORKS)
	test(`${framework}: Check Accessibility lists findings and goes to one`, async ({ page }) => {
		const errors = pageErrors(page);
		await open(page, framework);
		await ribbon(page).getByRole('button', { name: 'Check Accessibility' }).click();
		const pane = editor(page).locator('.xve-a11y-pane');
		await expect(pane).toBeVisible();
		await expect(pane.locator('section[data-severity="warning"] h3')).toContainText('Warnings');
		await expect(pane.getByRole('button', { name: /^Default sheet name: Sheet1/ })).toBeVisible();
		await pane.locator('button[data-rule="merged-cells"]').click();
		await expect.poll(() => nameBoxValue(page)).toBe('D2');
		await pane.getByRole('button', { name: 'Unmerge Cells' }).click();
		await expect(pane.locator('button[data-rule="merged-cells"]')).toHaveCount(0);
		await pane.getByRole('button', { name: 'Close' }).click();
		await expect(pane).toBeHidden();
		expect(errors).toEqual([]);
	});

for (const framework of FRAMEWORKS)
	test(`${framework}: proofing is disabled with a reason and File > Close asks first`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await open(page, framework);
		for (const name of ['Spelling', 'Thesaurus', 'Translate']) {
			const button = ribbon(page).getByRole('button', { name });
			await expect(button).toBeDisabled();
			await expect(button).toHaveAttribute(
				'aria-description',
				'Your host did not configure this proofing service.',
			);
		}
		// F7 and Shift+F7 are bound, but with no provider they open nothing.
		await grid(page).focus();
		await page.keyboard.press('F7');
		await page.keyboard.press('Shift+F7');
		await expect(
			editor(page).locator('[data-dialog="spelling"], [data-dialog="thesaurus"]'),
		).toHaveCount(0);
		// An edit makes the workbook dirty, so Close prompts; Cancel keeps it, Discard closes it.
		await goToCell(page, 'B2');
		await page.keyboard.type('x');
		await page.keyboard.press('Enter');
		const close = async () => {
			await editor(page).getByRole('button', { name: 'File', exact: true }).click();
			await editor(page).locator('[data-backstage-item="close"]').click();
		};
		await close();
		const prompt = page.locator('office-ui-message-dialog, [role="alertdialog"], dialog').first();
		await expect(prompt).toContainText('Discard unsaved changes and close this workbook?');
		await prompt.getByRole('button', { name: 'Cancel' }).click();
		await expect(grid(page)).toBeVisible();
		await close();
		await prompt.getByRole('button', { name: 'Discard' }).click();
		await expect(editor(page).locator('.xve-empty')).toBeVisible();
		expect(errors).toEqual([]);
	});
