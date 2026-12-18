import { expect, test } from '@playwright/test';

type Probe = Window & { closedApps?: WeakRef<HTMLElement>[] };

test('apps opened and closed repeatedly are collected', async ({ page }) => {
	await page.goto('/?local=1&name=Ada');
	await expect(page.locator('teams-app')).toBeVisible();
	await page.evaluate(async () => {
		const closed: WeakRef<HTMLElement>[] = [];
		for (let cycle = 1; cycle <= 3; cycle++) {
			const app = document.createElement('teams-app');
			app.setAttribute('workspace-id', `closed-${cycle}`);
			app.setAttribute('user-name', 'Ada');
			app.setAttribute('server-config', JSON.stringify({ mode: 'local', iceServers: [] }));
			app.style.cssText = 'position:fixed;inset:0;z-index:9999';
			document.body.append(app);
			while (!app.shadowRoot?.querySelector('.shell'))
				await new Promise((resolve) => setTimeout(resolve, 50));
			await new Promise((resolve) => setTimeout(resolve, 300));
			app.remove();
			closed.push(new WeakRef(app));
		}
		(window as Probe).closedApps = closed;
	});
	const session = await page.context().newCDPSession(page);
	await expect
		.poll(async () => {
			await session.send('HeapProfiler.collectGarbage');
			return page.evaluate(() => (window as Probe).closedApps!.filter((app) => app.deref()).length);
		})
		.toBe(0);
});
