import { fileURLToPath } from 'node:url';
import { expect, test } from '@playwright/test';
import type { Workbook } from 'ooxml-core/xlsx';
import {
	editor,
	FRAMEWORKS,
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
} from './helpers';

interface MentionEditor extends HTMLElement {
	workbook: Workbook;
	customization: unknown;
	saveBytes(): Promise<Uint8Array>;
	load(bytes: Uint8Array, name: string): Promise<void>;
}
const fixture = fileURLToPath(
	new URL('../../src/core/xlsx/__fixtures__/excel-threaded-comments.xlsx', import.meta.url),
);

for (const framework of FRAMEWORKS) {
	test(`${framework}: mentions a person from the host directory, saves and reopens the mention`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (await landingFileInput(page)).setInputFiles(fixture);
		await expect(grid(page)).toBeVisible();
		await expect
			.poll(() => editor(page).evaluate((node) => (node as MentionEditor).workbook != null))
			.toBe(true);
		await editor(page).evaluate((node) => {
			(node as MentionEditor).customization = {
				people: {
					search: async ({ query }: { query: string }) =>
						[
							{
								id: 'ada',
								displayName: 'Ada Lovelace',
								userId: 'ada@example.test',
								providerId: 'AD',
							},
							{ id: 'grace', displayName: 'Grace Hopper', email: 'grace@example.test' },
						].filter((p) => p.displayName.toLowerCase().includes(query)),
				},
			};
		});
		await goToCell(page, 'B2');
		await page.keyboard.press('Shift+F2');
		const dialog = editor(page).locator('[data-dialog="comment"]');
		const reply = dialog.getByLabel('Reply 1 (Parity Author)', { exact: true });
		await reply.fill('');
		await reply.pressSequentially('Hello @ada');
		const list = dialog.getByRole('listbox', { name: 'People to mention' });
		await expect(list.getByRole('option')).toHaveCount(1);
		await expect(reply).toHaveAttribute('aria-expanded', 'true');
		await reply.press('Enter');
		await expect(list).toBeHidden();
		await expect(reply).toHaveValue('Hello @Ada Lovelace ');
		await reply.pressSequentially('now @gr');
		await expect(list.getByRole('option')).toHaveCount(1);
		await reply.press('Escape');
		await expect(list).toBeHidden();
		await expect(dialog).toBeVisible();
		await reply.fill('Hello @Ada Lovelace now');
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		await editor(page).evaluate(async (node) => {
			const el = node as MentionEditor;
			await el.load(await el.saveBytes(), 'mentioned.xlsx');
		});
		const saved = await editor(page).evaluate((node) => {
			const message = (node as MentionEditor).workbook.sheets[0]!.comments[0]!.replies![0]!;
			const xml = new DOMParser().parseFromString(message.threadedXml!, 'text/xml');
			const mention = xml.getElementsByTagNameNS('*', 'mention')[0]!;
			return {
				text: message.text,
				start: mention.getAttribute('startIndex'),
				length: mention.getAttribute('length'),
			};
		});
		expect(saved).toEqual({ text: 'Hello @Ada Lovelace now', start: '6', length: '13' });
		expect(errors).toEqual([]);
	});

	test(`${framework}: leaves @ as plain text without a people directory`, async ({ page }) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (await landingFileInput(page)).setInputFiles(fixture);
		await expect(grid(page)).toBeVisible();
		await goToCell(page, 'B2');
		await page.keyboard.press('Shift+F2');
		const dialog = editor(page).locator('[data-dialog="comment"]');
		const reply = dialog.getByLabel('Reply 1 (Parity Author)', { exact: true });
		await reply.fill('');
		await reply.pressSequentially('Hi @ada');
		await expect(dialog.getByRole('listbox')).toHaveCount(0);
		await expect(reply).toHaveValue('Hi @ada');
		expect(errors).toEqual([]);
	});
}
