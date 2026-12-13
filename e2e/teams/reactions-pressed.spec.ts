import { expect, test, type Page } from '@playwright/test';

test('quick reaction buttons expose your toggle without counting someone else’s reaction', async ({
	page: ada,
	context,
}) => {
	const room = `reaction-pressed-${Date.now()}`;
	const general = (page: Page) => page.getByRole('heading', { name: '# General', exact: true });
	await ada.goto(`/?local=1&name=Ada&room=${room}`);
	await expect(general(ada)).toBeVisible();
	const bob = await context.newPage();
	await bob.goto(`/?local=1&name=Bob&room=${room}`);
	await expect(general(bob)).toBeVisible();

	const text = 'Synthetic release note';
	await ada.getByRole('textbox', { name: 'Message', exact: true }).fill(text);
	await ada.getByRole('button', { name: 'Send message', exact: true }).click();
	const row = (page: Page) => page.getByRole('article').filter({ hasText: text });
	const quick = (page: Page) =>
		row(page)
			.getByRole('toolbar', { name: 'Message actions', exact: true })
			.getByRole('button', { name: 'React 👍', exact: true });
	const pill = (page: Page, count: number) =>
		row(page).getByRole('button', { name: `👍 ${count}`, exact: true });

	await row(ada).focus();
	await expect(quick(ada)).toHaveAttribute('aria-pressed', 'false');
	await row(bob).focus();
	await expect(quick(bob)).toHaveAttribute('aria-pressed', 'false');
	await quick(bob).press('Enter');
	await expect(quick(bob)).toHaveAttribute('aria-pressed', 'true');
	await expect(pill(ada, 1)).toHaveAttribute('aria-pressed', 'false');
	await row(ada).focus();
	await expect(quick(ada)).toHaveAttribute('aria-pressed', 'false');

	await quick(ada).press('Enter');
	await expect(pill(ada, 2)).toHaveAttribute('aria-pressed', 'true');
	await expect(quick(ada)).toHaveAttribute('aria-pressed', 'true');
	await expect(quick(ada)).toBeFocused();
	await quick(ada).press('Space');
	await expect(pill(ada, 1)).toHaveAttribute('aria-pressed', 'false');
	await expect(quick(ada)).toHaveAttribute('aria-pressed', 'false');
	await expect(quick(ada)).toBeFocused();
	await expect(quick(bob)).toHaveAttribute('aria-pressed', 'true');
});
